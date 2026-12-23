"""Serialize Suite jobs on one child process. Only the child owns Playwright."""
import json
import os
from pathlib import Path
import queue
import secrets
import subprocess
import sys
import threading
from urllib.parse import urlsplit

from settings import ROOT, analysis as v2


class Interrupted(BaseException):
    """Control signal. Must not be swallowed by workflow retry handlers."""


class ServiceUnavailable(Interrupted):
    pass


def origin(url):
    parts = urlsplit(url)
    return parts.scheme, parts.hostname, parts.port or 443


# Only constructor arguments used by the existing workflow client cross the pipe.
# In particular, never serialize the broker, BigQuery credentials or run config.
CLIENT_FIELDS = (
    "url", "browser_channel", "user_data_dir", "file_input_selector",
    "upload_button_selector", "chat_input_selector", "send_selector",
    "response_selector", "wait_after_open", "response_timeout",
    "upload_classification", "classification_timeout", "upload_max_attempts",
    "upload_retry_delay", "diagnostic_dir",
)


def _reader(stream, messages):
    """Pipe I/O only. No browser objects or calls on this thread."""
    try:
        with stream:
            for line in stream:
                messages.put(line)
    except (ValueError, OSError):
        pass
    finally:
        messages.put(None)


class RemoteError(RuntimeError):
    """The child reported a recoverable, completed attempt."""


class Session:
    SCRIPT = Path(__file__).resolve().with_name("suite_worker.py")

    def __init__(self, run):
        self.run = run
        self.lock = threading.Lock()
        self.process = None
        self.reader = None
        self.messages = None
        self.blocked = ""
        self.failed_scopes = set()
        self.phase = "启动浏览器子进程"
        self.closed = False

    def _start(self):
        if self.process is not None:
            if self.process.poll() is None:
                return
            self._shutdown()
        self.phase = "启动浏览器子进程"
        self.run.suite_status("opening", self.phase + " · " + Path(sys.executable).name)
        # Windows venv may use a redirector. Its PID belongs to the launcher,
        # not necessarily to the interpreter that holds the other pipe ends.
        # Verify the fresh worker on our pipe before sending any report data.
        key = secrets.token_hex(16)
        self.process = subprocess.Popen(
            [sys.executable, "-B", "-u", str(self.SCRIPT)], cwd=ROOT,
            env={**os.environ, "PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8",
                 "MI_WORKER_START_ID": key},
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
            close_fds=True,
        )
        self.messages = queue.Queue()
        self.reader = threading.Thread(target=_reader, args=(self.process.stdout, self.messages),
                                       name="suite-pipe", daemon=True)
        self.reader.start()
        try:
            hello = self._read(45)
            if hello.get("type") != "hello" or hello.get("protocol") != "mi-1.1.4":
                raise RuntimeError("子进程版本或首条消息不匹配，请完整复制 mi_process_v114 文件夹")
            if hello.get("start_id") != key:
                raise RuntimeError("子进程未返回本次启动标识，已停止，未发送任务")
            pid = hello.get("pid")
            if type(pid) is not int or pid <= 0:
                raise RuntimeError("子进程未返回有效的 Python 进程号，已停止，未发送任务")
        except BaseException:
            self._shutdown()
            raise
        self.run.event(f"浏览器子进程已就绪 · 启动器 PID {self.process.pid} · Python PID {pid} · 主线程")

    def _write(self, data):
        buf = (json.dumps(data, ensure_ascii=True, separators=(",", ":")) + "\n").encode("ascii")
        self.process.stdin.write(buf)
        self.process.stdin.flush()

    def _read(self, seconds):
        # Protect against a hung driver or lost child, independently of the
        # site's upload/login/response limits. Each protocol event renews this.
        try:
            raw = self.messages.get(timeout=seconds)
        except queue.Empty:
            raise TimeoutError(self.phase + " · 子进程长时间无响应") from None
        if raw is None:
            raise ConnectionError(self.phase + " · 浏览器子进程已退出，请核对运行环境")
        msg = json.loads(raw)
        if not isinstance(msg, dict):
            raise RuntimeError("浏览器子进程消息格式错误")
        return msg

    def _shutdown(self):
        p, reader = self.process, self.reader
        self.process = self.reader = self.messages = None
        if p is None:
            return
        # EOF requests graceful shutdown and releases a child waiting for a gate.
        try:
            p.stdin.close()
        except (OSError, ValueError):
            pass
        try:
            p.wait(timeout=8)
        except subprocess.TimeoutExpired:
            # Only our dedicated worker, never any user browser process.
            try:
                p.terminate()
                p.wait(timeout=4)
            except (OSError, subprocess.TimeoutExpired):
                self.run.event("浏览器子进程退出较慢，请核对专用浏览器窗口")
        if reader is not None and reader.is_alive():
            reader.join(timeout=1)

    def close(self):
        with self.lock:
            self.closed = True
            self._shutdown()

    def _exchange(self, request, worker=None):
        self._start()
        self.run.gate()
        self._write(request)
        silence = 225
        while True:
            msg = self._read(silence)
            kind = msg["type"]
            if kind == "stage":
                self.phase = msg["message"]
                self.run.suite_status("opening", self.phase)
            elif kind == "status":
                self.run.suite_status(msg["status"], msg["message"])
                if msg["status"] == "prompt":
                    # No automatic request-level retry after the last verified file.
                    worker.at_prompt = True
                    self.phase = "填写及核对 Prompt"
                elif msg["status"] == "upload":
                    self.phase = "上传及分级"
                    opts = request["client"]
                    silence = max(225, (opts["upload_max_attempts"] + 6) *
                                  (opts["classification_timeout"] + opts["upload_retry_delay"] + 120))
                elif msg["status"] == "waiting":
                    self.phase = "等待 Productivity Suite 回复"
                    silence = max(225, request["client"]["response_timeout"] + 90)
            elif kind == "event":
                self.run.event(msg["message"])
            elif kind in ("gate", "authorize"):
                # A disconnected parent can never authorize a pending click.
                self.run.gate()
                if kind == "authorize":
                    if worker is None or worker.did_send:
                        raise RuntimeError("意外的发送请求，已停止")
                    worker.did_send = True
                    self.phase = "发送请求"
                self._write({"type": "continue", "for": kind})
            elif kind == "result":
                return msg["text"]
            elif kind == "blocked":
                raise ServiceUnavailable(msg["message"])
            elif kind == "error":
                raise RemoteError(msg["message"])
            else:
                raise RuntimeError("未知的浏览器子进程消息")

    def probe(self, channel, *, site=False):
        with self.lock:
            if self.closed:
                raise RuntimeError("浏览器子进程已关闭")
            return self._exchange({"op": "probe_site" if site else "probe", "channel": channel})

    def request(self, worker, client, text, files, ids):
        with self.lock:
            if self.closed:
                raise Interrupted("浏览器子进程已关闭")
            if self.blocked:
                raise ServiceUnavailable(self.blocked)
            if not isinstance(text, str) or not text.strip():
                raise ValueError(worker.label + " · 工作流未提供 Prompt，未打开页面或上传附件")
            if sum(p.stat().st_size for p in files) > v2.PS_MAX_BATCH_UPLOAD_BYTES:
                return json.dumps({"error": "Upload exceeds 40 MB. Split batch, keep all evidence."})
            options = {k: getattr(client, k) for k in CLIENT_FIELDS}
            for name in ("user_data_dir", "diagnostic_dir"):
                if options[name]:
                    options[name] = str(Path(options[name]).resolve())
            job = dict(op="ask", key=worker.key, label=worker.label, client=options,
                       files=[str(f.resolve()) for f in files], text=text, ids=ids,
                       login_timeout=self.run.cfg["login_timeout"])
            return self._request(worker, job, ids)

    def _request(self,worker,job,ids):
        cfg=self.run.cfg
        for attempt in range(cfg["retries"]+1):
            self.run.gate()
            worker.did_send=False
            worker.at_prompt=False
            self.run.suite_status("opening",worker.label+" · 正在建立独立对话")
            try:
                result=self._exchange(job, worker)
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
            except Interrupted:
                self._shutdown()
                raise
            except Exception as exc:
                if not isinstance(exc, RemoteError):
                    self._shutdown()
                reason=(str(exc) or type(exc).__name__).splitlines()[0][:280]
                self.run.event(("Prompt 或发送异常 · " if worker.at_prompt else "浏览器或上传异常 · ")+reason)
                if worker.did_send:
                    self.blocked="请求可能已提交，回复状态不明，请核对原对话后续跑，避免重复提交"
                    self.run.suite_status("blocked",self.blocked)
                    raise ServiceUnavailable(self.blocked) from exc
                if worker.at_prompt:
                    self.blocked=worker.label+" · 附件已确认，未发送，已停止自动重传 · "+reason
                    self.run.suite_status("blocked",self.blocked)
                    raise ServiceUnavailable(self.blocked) from exc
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



def check_start(channel, *, site=False):
    """Use the production worker. Site navigation requires an explicit opt-in."""
    class Check:
        def gate(self):
            pass

        def suite_status(self, status, message):
            print(message, flush=True)

        def event(self, message):
            print(message, flush=True)

    from importlib import metadata
    try:
        version = metadata.version("playwright")
    except metadata.PackageNotFoundError:
        version = "unknown"
    print("Python", sys.version.split()[0], "| Playwright", version, "|", channel, "| visible")
    test = Session(Check())
    try:
        result = test.probe(channel, site=site)
        if not isinstance(result, str) or not result.startswith("PASS"):
            raise RuntimeError("检查没有返回有效结果")
        print(result)
    except (ServiceUnavailable, Exception) as exc:
        print("FAIL ·", exc)
        return 1
    finally:
        test.close()
    return 0


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="仅启动本地测试页，不登录、不上传")
    parser.add_argument("--check", choices=("chrome", "msedge", "chromium"), required=True)
    raise SystemExit(check_start(parser.parse_args().check))
