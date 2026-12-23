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

    def before_send(self, page, chat, prompt):
        super().before_send(page, chat, prompt)
        # Parent records the ambiguous-send boundary BEFORE allowing the click.
        self.pipe.gate("authorize")
        self.poll(page)
        if " ".join(self.current_client._locator_text(chat).split()) != " ".join(prompt.split()):
            raise ServiceUnavailable("确认发送前内容发生变化，已停止，请检查对话")


def visible(page, selectors, timeout_ms=2500):
    end=time.monotonic()+timeout_ms/1000
    while True:
        for selector in selectors:
            try:
                el=page.locator(selector).first
                if el.is_visible():
                    return el,selector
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
        self.stage("创建独立标签页" if fresh else "复用浏览器会话，创建独立标签页")
        former = self.page
        self.page = self.context.new_page()
        if former and not former.is_closed():
            former.close()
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

    def _ready(self,client,page,worker,login_timeout):
        start=time.monotonic()
        told=False
        while time.monotonic()-start<login_timeout:
            self.pipe.gate()
            if page.is_closed():
                raise ConnectionError("Browser closed")
            if origin(page.url)==origin(client.url) and not page.locator('input[type=password]:visible').count():
                chat,_=visible(page,client._candidates(client.chat_input_selector,v2.PS_CHAT_INPUT_SELECTORS[:10]+["textarea"]),400)
                if chat:
                    page.wait_for_timeout(400)
                    old=page.locator(".role-assistant, .role-user, [id$='-assistant'], [id$='-user'], .classification-dropdown__control, "+v2.PS_CLASSIFICATION_INPUT_SELECTOR+":visible")
                    if old.count() or client._locator_text(chat).strip():
                        raise ConnectionError("打开的会话非空，请在该浏览器新建空白聊天后续跑")
                    self.pipe.suite_status("ready", worker.label+" · 会话就绪")
                    return
            if not told and time.monotonic()-start>6:
                told=True
                self.pipe.suite_status("login","请在 Productivity Suite 窗口完成登录，系统将自动继续")
                page.bring_to_front()
            page.wait_for_timeout(600)
        raise ServiceUnavailable("登录或页面就绪超时，进度已保存")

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
            try:
                self._ready(client, page, SimpleNamespace(label="连接检查"), 600)
            except ServiceUnavailable:
                raise ServiceUnavailable("网站已打开，10 分钟内未确认登录和空白对话框") from None
            return "PASS · 已识别 Productivity Suite 空白对话框。未上传文件，未发送消息。"
        if job["op"] != "ask":
            raise ValueError("未知操作")
        client = v2.ProductivitySuitePlaywrightClient(**job["client"])
        worker = BrowserCallbacks(self.pipe, client, job["key"], job["label"])
        client.broker = worker
        client._first_visible = visible
        page = self._open(client)
        self._ready(client, page, worker, job["login_timeout"])
        self.pipe.gate()
        attachments = [Path(str(p)) for p in job["files"]]
        self.phase = "上传及对话"
        self.pipe.suite_status("upload", f"{worker.label} · 附件 0/{len(attachments)}")
        return client._ask_page(page, job["text"], attachments, job["ids"])

    def serve(self):
        try:
            # Remove the startup marker before Playwright starts any processes.
            start_id = os.environ.pop("MI_WORKER_START_ID", "")
            if not start_id:
                return
            self.pipe.emit("hello", protocol="mi-1.1.1", start_id=start_id, pid=os.getpid())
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
