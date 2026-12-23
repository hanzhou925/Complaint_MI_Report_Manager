"""Main-thread browser process for the local Complaint MI manager.

No listening socket, no request files. The controller and this program exchange
one request at a time over inherited anonymous pipes. Only the parent commits
checkpoints, counts retries, writes the history and decides whether to send.
"""
import json
import os
from pathlib import Path
import sys
import threading
import time
from types import SimpleNamespace

# In the non-destructive upgrade, the existing project sits one level above
# these two transport modules. Keep this directory first for the new suite.
HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE), str(HERE.parent)]

from engine import Worker
import editor
from settings import analysis as v2
from suite import Interrupted, ServiceUnavailable, origin


class Pipe:
    def __init__(self, source, destination):
        self.source = source
        self.destination = destination

    def emit(self, kind, **data):
        packet = json.dumps(dict(type=kind, **data), ensure_ascii=True, separators=(",", ":"))
        self.destination.write((packet + "\n").encode("ascii"))
        self.destination.flush()

    def read(self):
        line = self.source.readline()
        if not line:
            raise EOFError()
        return json.loads(line)

    def gate(self, kind="gate"):
        self.emit(kind)
        if self.read() != {"type": "continue", "for": kind}:
            raise Interrupted("Manager 已停止，未授权发送")

    def suite_status(self, status, message):
        self.emit("status", status=status, message=message)

    def event(self, message):
        self.emit("event", message=message)


class BrowserCallbacks(Worker):
    """Reuse v1's browser validation methods, without a report worker or files."""
    def __init__(self, pipe, client, key, label):
        self.pipe = pipe
        # Worker.poll only consults stop before sending. Actual control is
        # synchronous at the parent gates; once sent, finish collecting the reply.
        self.run = SimpleNamespace(gate=pipe.gate, stop=threading.Event(),
                                   event=pipe.event, suite_status=pipe.suite_status)
        self.key = key
        self.label = label
        self.current_client = client
        self.did_send = False

    def uploaded(self, i, total, page):
        super().uploaded(i, total, page)
        if i == total:
            self.pipe.suite_status("prompt", self.label+" · 附件已全部确认，准备输入 Prompt")

    def before_send(self, page, chat, prompt):
        # Some rich editors reconcile text after the send button appears.
        for _ in range(5):
            self.poll(page)
            if editor.normalized(self.current_client._locator_text(chat)) == editor.normalized(prompt):
                break
            page.wait_for_timeout(160)
        super().before_send(page, chat, prompt)
        # Parent records the ambiguous-send boundary BEFORE allowing the click.
        self.pipe.suite_status("prompt", self.label+" · Prompt 全文核对通过，准备发送")
        self.pipe.gate("authorize")
        self.poll(page)
        if " ".join(self.current_client._locator_text(chat).split()) != " ".join(prompt.split()):
            raise ServiceUnavailable("确认发送前内容发生变化，已停止，请检查对话")


def visible(page, selectors, timeout_ms=2500):
    end=time.monotonic()+timeout_ms/1000
    while True:
        for selector in selectors:
            try:
                matches = page.locator(selector)
                for i in range(matches.count()):
                    el = matches.nth(i)
                    if el.is_visible():
                        return el, selector
            except Exception:
                if page.is_closed():
                    raise
        if time.monotonic()>=end:
            return None,None
        page.wait_for_timeout(200)


class BrowserSession:
    def __init__(self, pipe):
        self.pipe = pipe
        self.driver = self.context = self.browser = self.page = None
        self.identity = None
        self.phase = "初始化"

    def stage(self, text):
        self.phase = text
        self.pipe.emit("stage", message=text)

    def _shutdown(self):
        for obj, op in ((self.context, "close"), (self.browser, "close"), (self.driver, "stop")):
            if obj is not None:
                try:
                    getattr(obj, op)()
                except Exception:
                    pass
        self.driver = self.context = self.browser = self.page = None
        self.identity = None

    def _launch(self, client):
        self.stage("启动 Playwright 驱动")
        from playwright.sync_api import sync_playwright
        self.driver = sync_playwright().start()
        args = {"headless": False, "timeout": 180000}
        if client.browser_channel != "chromium":
            args["channel"] = client.browser_channel
        self.stage(f"启动可见浏览器 · {client.browser_channel} · 最长 180 秒")
        if client.user_data_dir:
            self.context = self.driver.chromium.launch_persistent_context(client.user_data_dir, **args)
        else:
            self.browser = self.driver.chromium.launch(**args)
            self.stage("浏览器已启动，正在建立会话")
            self.context = self.browser.new_context()

    def _open(self, client, probe=False):
        identity = (client.browser_channel, client.user_data_dir, origin(client.url))
        if self.context and (self.identity != identity or self.browser and not self.browser.is_connected()):
            self._shutdown()
        fresh = self.context is None
        if fresh:
            self._launch(client)
            self.identity = identity
        if self.page is None or self.page.is_closed():
            self.stage("创建专用标签页")
            blank = next((p for p in self.context.pages if p.url == "about:blank"), None)
            self.page = blank or self.context.new_page()
        else:
            self.stage("复用同一标签页，重新打开空白对话")
            # Force a full document change even for a single-page application.
            # Keep SSO cookies. Never close a user-created or SSO popup.
            self.page.goto("about:blank", wait_until="domcontentloaded", timeout=15000)
        page = self.page
        if fresh:
            page.bring_to_front()
        self.pipe.gate()
        if probe:
            self.stage("检查本地空白页 · 无上传")
            page.goto("about:blank")
            page.set_content("<title>Complaint MI</title><h2>Chrome / Edge launch OK</h2>"
                             "<p>Local test only. This window will close automatically.</p>")
            page.wait_for_timeout(3000)
            if page.title() != "Complaint MI":
                raise RuntimeError("未能显示本地测试页")
        else:
            self.stage("浏览器已启动，正在访问 Productivity Suite · 最长 60 秒")
            page.goto(client.url, wait_until="domcontentloaded", timeout=60000)
            self.stage("网站已打开，正在检查登录和对话框")
        return page

    def _ready(self, client, page, worker, login_timeout):
        start = time.monotonic()
        shown = None
        last_update = 0
        last_reason = "页面尚未就绪"
        alerted = False
        while time.monotonic() - start < login_timeout:
            self.pipe.gate()
            if page.is_closed():
                raise ConnectionError("专用标签页已关闭")
            try:
                scope, chat, status, reason = editor.locate(page, client)
                if chat is not None:
                    # Give the SPA a chance to restore old messages before upload.
                    page.wait_for_timeout(400)
                    self.pipe.gate()
                    scope, chat, status, reason = editor.locate(page, client)
                    if chat is not None:
                        self.pipe.suite_status("ready", worker.label+" · 已识别空白聊天框")
                        return scope, chat
            except Exception as exc:
                if page.is_closed():
                    raise
                status = "checking"
                reason = "页面正在切换或选择器不可用（" + type(exc).__name__ + "）"
            elapsed = int(time.monotonic() - start)
            last_reason = reason
            if elapsed >= 6 and (shown != (status, reason) or elapsed - last_update >= 15):
                shown = status, reason
                last_update = elapsed
                self.pipe.suite_status(status, f"{worker.label} · {reason} · 已等 {elapsed} 秒，上限 {login_timeout} 秒")
                if not alerted:
                    page.bring_to_front()
                    alerted = True
            page.wait_for_timeout(500)
        raise ServiceUnavailable(f"{worker.label} · 等待超时 · {last_reason}，未发送本次请求")

    def process(self, job):
        if threading.current_thread() is not threading.main_thread():
            raise RuntimeError("Playwright must run on the worker process main thread")
        if job["op"] == "probe":
            client = SimpleNamespace(browser_channel=job["channel"], user_data_dir=None, url="about:blank")
            self._open(client, probe=True)
            return "PASS · 独立进程主线程已打开本地测试页。本次未连接公司网站。"
        if job["op"] == "probe_site":
            # Dedicated, opt-in check. No report, upload, prompt or send code.
            client = v2.ProductivitySuitePlaywrightClient(
                url="https://ai.global.hsbc/", browser_channel=job["channel"])
            page = self._open(client)
            self._ready(client, page, SimpleNamespace(label="连接检查"), 600)
            return "PASS · 已识别 Productivity Suite 空白对话框。未上传文件，未发送消息。"
        if job["op"] != "ask":
            raise ValueError("未知操作")
        if not isinstance(job.get("text"), str) or not job["text"].strip():
            raise ServiceUnavailable("工作流未提供 Prompt，未上传附件")
        client = v2.ProductivitySuitePlaywrightClient(**job["client"])
        worker = BrowserCallbacks(self.pipe, client, job["key"], job["label"])
        client.broker = worker
        page = self._open(client)
        page, chat = self._ready(client, page, worker, job["login_timeout"])
        chat_selectors = client._candidates(client.chat_input_selector, v2.PS_CHAT_INPUT_SELECTORS)
        send_selectors = client._candidates(client.send_selector, v2.PS_SEND_SELECTORS)

        attachments = [Path(str(p)) for p in job["files"]]

        def guard():
            self.pipe.gate()
            worker.poll(page)

        def prompt_status(message):
            self.pipe.suite_status("prompt", worker.label+" · "+message)

        def write_prompt(scope, target, prompt):
            editor.fill(scope, target, prompt, progress=prompt_status, gate=guard)

        def find(scope, selectors, timeout_ms=2500):
            if selectors == chat_selectors:
                self.phase = "填写 Prompt"
                return editor.for_prompt(scope, client, chat, timeout_ms, worker.poll), "Suite composer"
            if selectors == send_selectors:
                self.phase = "等待发送按钮"
                prompt_status("已填入 Prompt，正在等待发送按钮可用")
                end = time.monotonic() + timeout_ms / 1000
                while time.monotonic() < end:
                    guard()
                    button, used = visible(scope, selectors, 0)
                    if button is not None and button.is_enabled() and button.evaluate(
                            """el => {const b=el.closest("button")||el;
                            return !b.disabled && b.getAttribute("aria-disabled") !== "true"}""",
                            timeout=1200):
                        return button, used
                    page.wait_for_timeout(200)
                raise ServiceUnavailable("发送按钮仍不可用，未点击，未自动重传附件")
            return visible(scope, selectors, timeout_ms)

        client._first_visible = find
        client._locator_text = editor.text
        client._fill_chat = write_prompt
        # The button is already enabled. A timeout after dispatch is ambiguous,
        # so never follow the click with a second JavaScript click.
        client._click_send = lambda button: button.click(timeout=5000)
        self.pipe.gate()
        worker.poll(page)
        if (self.page.locator(editor.HISTORY).count() or page.locator(editor.HISTORY).count()
                or editor.text(chat).strip()):
            raise ServiceUnavailable("上传前对话已发生变化，请在原标签页新建空白对话")
        # Keep the existing workflow's upload, classification, click, response
        # polling and output format. Only adapt the Suite editor and send guards.
        self.phase = "上传及对话"
        self.pipe.suite_status("upload", f"{worker.label} · 附件 0/{len(attachments)}")
        return client._ask_page(page, job["text"], attachments, job["ids"])

    def serve(self):
        try:
            # Remove the startup marker before Playwright starts any processes.
            start_id = os.environ.pop("MI_WORKER_START_ID", "")
            if not start_id:
                return
            self.pipe.emit("hello", protocol="mi-1.1.4", start_id=start_id, pid=os.getpid())
            del start_id
            while True:
                job = self.pipe.read()
                self.phase = "准备会话"
                try:
                    text = self.process(job)
                except (BrokenPipeError, EOFError):
                    return
                except ServiceUnavailable as exc:
                    self.pipe.emit("blocked", message=str(exc)[:400])
                except Exception as exc:
                    reason = (str(exc).strip() or type(exc).__name__).splitlines()[0][:280]
                    # Keep a functioning signed-in context after an attachment
                    # failure; a failed launch must not leave a stale driver.
                    if self.page is None or self.page.is_closed() or self.browser and not self.browser.is_connected():
                        self._shutdown()
                    self.pipe.emit("error", message=f"{self.phase} · {reason}")
                else:
                    self.pipe.emit("result", text=text)
                    del text
                finally:
                    del job
        except (EOFError, BrokenPipeError, Interrupted):
            pass
        finally:
            self._shutdown()


def main(session_class=BrowserSession):
    # Protect the stdout protocol from legacy workflow print() diagnostics.
    pipe = Pipe(sys.stdin.buffer, sys.stdout.buffer)
    sys.stdout = sys.stderr
    session_class(pipe).serve()


if __name__ == "__main__":
    main()
