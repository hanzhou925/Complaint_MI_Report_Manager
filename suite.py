"""One Playwright owner thread per run. Each request uses a clean page."""
import json
import time
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urlsplit

from settings import analysis as v2

class Interrupted(BaseException):
    """Control signal. Must not be swallowed by workflow retry handlers."""

class ServiceUnavailable(Interrupted):
    pass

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

def origin(url):
    parts=urlsplit(url)
    return parts.scheme,parts.hostname,parts.port or 443

class Session:
    def __init__(self, run):
        self.run=run
        self.pool=ThreadPoolExecutor(1,thread_name_prefix="suite")
        self.driver=self.context=self.browser=self.page=None
        self.routed=None
        self.blocked=""
        self.failed_scopes=set()

    def close(self):
        self.pool.submit(self._shutdown).result()
        self.pool.shutdown()

    def _shutdown(self):
        for obj,op in [(self.context,"close"),(self.browser,"close"),(self.driver,"stop")]:
            if obj:
                try:
                    getattr(obj,op)()
                except Exception:
                    pass
        self.driver=self.context=self.browser=self.page=None

    def request(self,worker,client,text,files,ids):
        return self.pool.submit(self._request,worker,client,text,files,ids).result()

    def _open(self,client):
        from playwright.sync_api import sync_playwright
        if not self.context:
            self.driver=sync_playwright().start()
            args={"headless":False}
            if client.browser_channel!="chromium":
                args["channel"]=client.browser_channel
            if client.user_data_dir:
                self.context=self.driver.chromium.launch_persistent_context(client.user_data_dir,**args)
            else:
                self.browser=self.driver.chromium.launch(**args)
                self.context=self.browser.new_context()
        former=self.page
        self.page=self.context.new_page()
        if former and not former.is_closed():
            former.close()
        page=self.page
        page.goto(client.url,wait_until="domcontentloaded",timeout=60000)
        return page

    def _ready(self,client,page,worker):
        start=time.monotonic()
        told=False
        config=self.run.cfg
        while time.monotonic()-start<config["login_timeout"]:
            self.run.gate()
            if page.is_closed():
                raise ConnectionError("Browser closed")
            if origin(page.url)==origin(client.url) and not page.locator('input[type=password]:visible').count():
                chat,_=visible(page,client._candidates(client.chat_input_selector,v2.PS_CHAT_INPUT_SELECTORS[:10]+["textarea"]),400)
                if chat:
                    page.wait_for_timeout(400)
                    old=page.locator(".role-assistant, .role-user, [id$='-assistant'], [id$='-user'], .classification-dropdown__control, "+v2.PS_CLASSIFICATION_INPUT_SELECTOR+":visible")
                    if old.count() or client._locator_text(chat).strip():
                        raise ConnectionError("打开的会话非空，请在该浏览器新建空白聊天后续跑")
                    self.run.suite_status("ready", worker.label+" · 会话就绪")
                    return
            if not told and time.monotonic()-start>6:
                told=True
                self.run.suite_status("login","请在 Productivity Suite 窗口完成登录，系统将自动继续")
                page.bring_to_front()
            page.wait_for_timeout(600)
        raise ServiceUnavailable("登录或页面就绪超时，进度已保存")

    def _request(self,worker,client,text,files,ids):
        if self.blocked:
            raise ServiceUnavailable(self.blocked)
        if sum(p.stat().st_size for p in files)>v2.PS_MAX_BATCH_UPLOAD_BYTES:
            return json.dumps({"error":"Upload exceeds 40 MB. Split batch, keep all evidence."})
        self.routed=worker
        client._first_visible=visible
        worker.current_client=client
        cfg=self.run.cfg
        for attempt in range(cfg["retries"]+1):
            self.run.gate()
            worker.did_send=False
            self.run.suite_status("opening",worker.label+" · 正在建立独立对话")
            try:
                page=self._open(client)
                self._ready(client,page,worker)
                self.run.suite_status("upload",worker.label+f" · 附件 0/{len(files)}")
                result=client._ask_page(page,text,files,ids)
                # The original contract owns malformed, partial and evidence-related replies.
                offline = not result.strip() or any(x in result.lower() for x in
                    ("service unavailable","too many requests","rate limit exceeded","bad gateway","gateway timeout"))
                if offline:
                    self.failed_scopes.add(tuple(ids or [worker.key]))
                    if len(self.failed_scopes)>=3:
                        raise ServiceUnavailable("连续无响应或服务不可用，AI 队列已暂停。检查原对话后续跑")
                    self.run.event("服务无响应，已保存本次尝试，将执行页面恢复")
                else:
                    self.failed_scopes.clear()
                self.run.suite_status("ready","正在校验回复")
                return result
            except ServiceUnavailable as exc:
                self.blocked=str(exc)
                self.run.suite_status("blocked",self.blocked)
                raise
            except Exception as exc:
                reason=str(exc).splitlines()[0][:280] or type(exc).__name__
                self.run.event("浏览器或上传异常 · "+reason)
                if worker.did_send:
                    self.blocked="请求已提交但回复状态不明，请核对原对话后续跑，避免重复提交"
                    self.run.suite_status("blocked",self.blocked)
                    raise ServiceUnavailable(self.blocked) from exc
                if self.page is None or self.page.is_closed() or self.browser and not self.browser.is_connected():
                    self._shutdown()
                if attempt<cfg["retries"]:
                    self.run.suite_status("retry","重新建立对话 · "+reason)
                    self.run.wait(min(60,5*2**attempt))
                    continue
                if "Upload/classification failed" in reason:
                    self.failed_scopes.add(tuple(ids or [worker.key]))
                    if len(self.failed_scopes)<3:
                        return json.dumps({"error":"Verified file upload failed: "+reason})
                self.blocked="浏览器或附件服务持续异常 · "+reason
                self.run.suite_status("blocked",self.blocked)
                raise ServiceUnavailable(self.blocked)
