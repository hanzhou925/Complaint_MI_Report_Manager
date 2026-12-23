"""Add-on entry point. All v1 files and the original launcher stay in place."""
from pathlib import Path
import socket
import sys


HERE = Path(__file__).resolve().parent
ROOT = HERE.parent


def main():
    if not (ROOT / "app.py").is_file() or not (ROOT / "workflows").is_dir():
        print("请将升级包中的两个 bat 和 mi_process_v11 文件夹放到原版 app.py 所在目录。")
        return 1
    # Make our two transport modules win over v1; all other modules come from
    # the user's installed copy, including any company-specific workflow edits.
    sys.path.insert(0, str(ROOT))
    sys.path.insert(0, str(HERE))
    import suite
    import engine
    if engine.Session is not suite.Session or suite.Session.SCRIPT != HERE / "suite_worker.py":
        raise RuntimeError("独立浏览器模块未加载，已停止。请检查试用包目录结构。")
    if sys.argv[1:2] == ["--check"]:
        channel = sys.argv[2] if len(sys.argv) == 3 else "chrome"
        if channel not in ("chrome", "msedge", "chromium"):
            return 1
        return suite.check_start(channel)

    import app
    # Mark this UI in memory without overwriting the v1 HTML on disk.
    class ProcessHandler(app.Handler):
        def send(self, body, mime="application/json", code=200):
            if mime == "text/html" and isinstance(body, bytes):
                body = body.replace(b"<title>Complaint MI", b"<title>v1.1 | Complaint MI", 1)
                body = body.replace(b"v1.0</span>", "v1.1 · 独立浏览器进程</span>".encode(), 1)
            return super().send(body, mime, code)
    app.Handler = ProcessHandler
    if "--port" not in sys.argv:
        with socket.socket() as check:
            check.settimeout(1)
            if check.connect_ex(("127.0.0.1", 8769)) == 0:
                print("8769 端口已使用。请先在旧版停止并保存，关闭旧版服务窗口，再重新启动本版本。")
                return 1
    print("Complaint MI v1.1 · 独立浏览器进程", flush=True)
    print("Python:", sys.executable, flush=True)
    app.main()
    return 0


if __name__ == "__main__":
    sys.exit(main())
