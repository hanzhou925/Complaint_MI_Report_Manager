"""Add-on entry point. All v1 files and the original launcher stay in place."""
from pathlib import Path
import socket
import sys


HERE = Path(__file__).resolve().parent
ROOT = HERE.parent


def main():
    print("Complaint MI v1.1.3 · AI 按板块排队", flush=True)
    print("Python:", sys.executable, flush=True)
    if not (ROOT / "app.py").is_file() or not (ROOT / "workflows").is_dir():
        print("FAIL · 请把两个 BAT 和 mi_process_v113 文件夹放到原来 app.py 所在目录。")
        return 1
    if not all((HERE / name).is_file() for name in ("engine.py", "suite.py", "suite_worker.py", "editor.py", "ui.js")):
        print("FAIL · 请完整复制 mi_process_v113 文件夹。")
        return 1
    # Load the coordinator and browser modules for this entry point from HERE.
    # Workflows, settings and run history still come from
    # the user's installed copy, including any company-specific workflow edits.
    sys.path.insert(0, str(ROOT))
    sys.path.insert(0, str(HERE))
    import suite
    import engine
    if Path(engine.__file__).resolve() != HERE / "engine.py" or engine.Session is not suite.Session or suite.Session.SCRIPT != HERE / "suite_worker.py":
        raise RuntimeError("独立浏览器模块未加载，已停止。请检查试用包目录结构。")
    if sys.argv[1:2] in (["--check"], ["--check-site"]):
        channel = sys.argv[2] if len(sys.argv) >= 3 else "chrome"
        if len(sys.argv) > 3 or channel not in ("chrome", "msedge", "chromium"):
            print("FAIL · 请使用 chrome、msedge 或 chromium。")
            return 1
        site = sys.argv[1] == "--check-site"
        if site:
            print("将访问 https://ai.global.hsbc/ ，请在浏览器内正常登录。不会上传文件或发送消息。")
        else:
            print("仅打开本地测试页。不会访问公司网站或提交数据。")
        return suite.check_start(channel, site=site)

    import app
    # Mark this UI in memory without overwriting the v1 HTML on disk.
    class ProcessHandler(app.Handler):
        def send(self, body, mime="application/json", code=200):
            if mime == "text/html" and isinstance(body, bytes):
                body = body.replace(b"<title>Complaint MI", b"<title>v1.1.3 | Complaint MI", 1)
                for stamp in ("v1.0", "v1.1 · 独立浏览器进程"):
                    body = body.replace((stamp + "</span>").encode(),
                                        "v1.1.3 · AI 按板块排队</span>".encode(), 1)
                body = body.replace("按下列顺序生成合并报告。使用右侧箭头调整顺序。".encode(),
                    "只运行勾选的板块。取消勾选可保留配置路径。箭头调整 AI 处理和合并顺序，CpK 无需 AI。".encode(), 1)
                body = body.replace("等待登录（秒）".encode(), "登录及对话框等待上限（秒）".encode(), 1)
            elif mime == "text/javascript" and isinstance(body, bytes):
                # Extend the current UI without overwriting the user's web assets.
                body = (HERE / "ui.js").read_bytes()
            return super().send(body, mime, code)
    app.Handler = ProcessHandler
    if "--port" not in sys.argv:
        with socket.socket() as check:
            check.settimeout(1)
            if check.connect_ex(("127.0.0.1", 8769)) == 0:
                print("8769 端口已使用。请先在旧版停止并保存，关闭旧版服务窗口，再重新启动本版本。")
                return 1
    app.main()
    return 0


if __name__ == "__main__":
    sys.exit(main())
