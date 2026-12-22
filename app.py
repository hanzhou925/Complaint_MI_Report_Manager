"""Loopback-only UI. No third-party web server, external assets or telemetry."""
import argparse
import json
import os
import re
import secrets
import subprocess
import sys
import threading
import time
import webbrowser
from copy import deepcopy
from http.server import BaseHTTPRequestHandler,ThreadingHTTPServer
from pathlib import Path

from engine import Coordinator,merge_files
from settings import ROOT,RUNS,DEFAULTS,EXTRA,DEMO,read,write,catalog,prepare,freeze,counts,default_settings,required,combine

TOKEN=secrets.token_urlsafe(32)
LOCK=threading.RLock()
ACTIVE=None
ACTIVE_THREAD=None
LAST=None
PREFS=RUNS/"preferences.json"

def local_dialog(kind):
    import tkinter as tk
    from tkinter import filedialog
    root=tk.Tk()
    root.withdraw()
    root.wm_attributes("-topmost",True)
    if kind in ("json","xlsx","csv"):
        selection=filedialog.askopenfilename(parent=root,title="Complaint MI · Select file",
                                             filetypes=[(kind.upper(),"*."+kind)])
        sys.stdout.buffer.write(selection.encode("utf-8"))
    else:
        root.deiconify()
        root.title("Complaint MI")
        root.geometry("390x128+%d+%d"%(max(0,root.winfo_screenwidth()-430),max(0,root.winfo_screenheight()-210)))
        message={"login":"请完成 Productivity Suite 登录","completed":"报告生成完成","draft":"离线预览已完成",
                 "incomplete":"有项目需要处理，请查看运行记录","interrupted":"任务已暂停，进度已保存"}.get(kind,"请查看运行状态")
        tk.Label(root,text="Complaint MI   /   Report Manager",font=("Segoe UI",12,"bold"),fg="#166459").pack(pady=10)
        tk.Label(root,text=message,font=("Microsoft YaHei UI",10)).pack()
        tk.Button(root,text="OK",command=root.destroy,width=10).pack(pady=6)
        root.after(15000,root.destroy)
        root.mainloop()

def notify(kind):
    if sys.platform=="win32" and os.environ.get("MI_NO_ALERTS")!="1":
        try:
            subprocess.Popen([sys.executable,"-B",str(Path(__file__).resolve()),"--dialog",kind],
                 creationflags=subprocess.CREATE_NO_WINDOW,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
        except OSError:
            pass

def locate(name):
    if not re.fullmatch(r"\d{4}-\d\d_\d{8}_\d{6}_[a-f0-9]{6}",name or ""):
        raise ValueError("运行编号无效")
    p=(RUNS/name).resolve()
    if p.parent!=RUNS or not p.is_dir():
        raise ValueError("找不到运行记录")
    return p

def busy():
    return bool(ACTIVE_THREAD and ACTIVE_THREAD.is_alive())

def state(name):
    if ACTIVE and ACTIVE.path.name==name and busy():
        with ACTIVE.lock:
            result=deepcopy(ACTIVE.state)
            if ACTIVE.started:
                result["elapsed"]=round(ACTIVE.elapsed+time.monotonic()-ACTIVE.started,1)
            return result
    value=read(locate(name)/"status.json")
    if value["status"] in ("running","paused","stopping"):
        value.update(status="interrupted",suite="idle",message="")
    return value

def history():
    result=[]
    for f in sorted(RUNS.glob("*/status.json"),key=lambda x:x.stat().st_mtime,reverse=True):
        try:
            s=state(f.parent.name)
            result.append({k:s[k] for k in ("id","created","month","mode","status","total")})
        except (ValueError,KeyError,OSError):
            pass
    return result

def launch(data,action):
    global ACTIVE,ACTIVE_THREAD,LAST
    with LOCK:
        if busy():
            raise ValueError("已有任务正在运行，请先查看当前进度")
        if action=="start":
            path=freeze(data)
            if data.get("mode")!="demo":
                # Only configuration choices are retained. Never persist browser credentials.
                write(PREFS,{k:v for k,v in data.items() if k in DEFAULTS and k not in ("pages","options")})
        else:
            path=locate(data["id"])
            old=state(path.name)
            if action in ("resume","retry") and old["status"] in ("completed","draft"):
                raise ValueError("此运行已完成")
            if action=="combine" and (old["mode"] in ("preview","demo") or not all(
                    "pptx" in p["files"] for p in old["parts"].values())):
                raise ValueError("请先完成正式 HTML/PPTX 输出")
        ACTIVE=Coordinator(path)
        ACTIVE.notify=notify
        LAST=path.name
        ACTIVE.save()
        def execute(job):
            job.execute(action)
            notify(job.state["status"])
        ACTIVE_THREAD=threading.Thread(target=execute,args=(ACTIVE,),daemon=False)
        ACTIVE_THREAD.start()
        return {"id":LAST}

def request(op,d):
    global ACTIVE_THREAD,LAST,ACTIVE
    if op=="init":
        cfg=default_settings()
        if PREFS.exists():
            cfg.update(read(PREFS))
        return {"config":cfg,"options":EXTRA,"demo":catalog(DEMO["analysis"]),"history":history(),
                "active":ACTIVE.path.name if busy() and ACTIVE else None,"last":LAST,"runs":str(RUNS),"python":sys.executable}
    if op=="pages":
        return catalog(d["path"])
    if op=="status":
        return {"run":state(d["id"]),"active":ACTIVE.path.name if busy() and ACTIVE else None}
    if op=="history":
        return history()
    if op=="check":
        c,info,_,notes=prepare(d)
        n=counts(c,info)
        return {"counts":n,"notes":notes,"total":sum(n.values())}
    if op in ("start","retry","resume","combine","rebuild"):
        return launch(d,op)
    if op in ("pause","stop","continue"):
        if not busy() or ACTIVE.path.name!=d["id"]:
            raise ValueError("该运行已不在执行")
        ACTIVE.control(op)
        return {}
    if op=="browse":
        if d["type"] not in ("json","csv","xlsx"):
            raise ValueError("不支持的文件类型")
        r=subprocess.run([sys.executable,"-B",str(Path(__file__).resolve()),"--dialog",d["type"]],
               capture_output=True,creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
        if r.returncode:
            raise ValueError("无法启动文件选择器，请粘贴完整路径")
        return r.stdout.decode("utf-8")
    if op=="open":
        root=locate(d["id"]) if d.get("id") else RUNS
        file=d.get("file") or ""
        target=(root/file).resolve()
        if target!=root and (not target.is_relative_to(root) or target.suffix.lower() not in (".html",".pptx") or not target.is_file()):
            raise ValueError("无效输出")
        os.startfile(str(target))
        return {}
    if op=="merge_existing":
        with LOCK:
            if busy():
                raise ValueError("请等待当前任务完成")
            p=Path(required(d["path"],".json","Combined report config"))
            spec=combine.load_config(p)
            pairs=[(combine.resolve_path(x["html"],p.parent),combine.resolve_path(x["pptx"],p.parent)) for x in spec["sources"]]
            for h,t in pairs:
                if h.suffix.lower()!=".html" or t.suffix.lower()!=".pptx" or not h.is_file() or not t.is_file():
                    raise ValueError("来源需为已完成的 HTML 及配套 PPTX")
            dest=RUNS/"manual_merges"/(time.strftime("%Y%m%d_%H%M%S")+"_"+secrets.token_hex(3))
            ACTIVE=None
            ACTIVE_THREAD=threading.current_thread()
        try:
            merge_files(pairs,dest,spec.get("title") or "Monthly Complaint Management Report")
            if sys.platform=="win32":
                os.startfile(str(dest))
            return str(dest)
        finally:
            ACTIVE_THREAD=None
    raise ValueError("未知操作")

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass

    def send(self,body,mime="application/json",code=200):
        if not isinstance(body,bytes):
            body=json.dumps(body,ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header("Content-Type",mime+"; charset=utf-8")
        self.send_header("Content-Length",str(len(body)))
        self.send_header("Cache-Control","no-store")
        self.send_header("X-Content-Type-Options","nosniff")
        self.send_header("Content-Security-Policy","default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'; base-uri 'none'; form-action 'none'")
        self.end_headers()
        self.wfile.write(body)

    def valid_host(self):
        return self.headers.get("Host")=="127.0.0.1:"+str(self.server.server_port)

    def do_GET(self):
        if not self.valid_host() or self.path not in ("/","/style.css","/ui.js"):
            return self.send({},code=404)
        filename,mime={"/":("index.html","text/html"),"/style.css":("style.css","text/css"),"/ui.js":("ui.js","text/javascript")}[self.path]
        body=(ROOT/"web"/filename).read_bytes().replace(b"__NONCE__",TOKEN.encode())
        self.send(body,mime)

    def do_POST(self):
        if not self.valid_host() or not secrets.compare_digest(self.headers.get("X-MI-Token",""),TOKEN):
            return self.send({},code=403)
        if self.headers.get("Origin") not in (None,"http://"+self.headers["Host"]):
            return self.send({},code=403)
        try:
            size=int(self.headers["Content-Length"])
            if not 0<size<1_000_000:
                raise ValueError("请求长度无效")
            d=json.loads(self.rfile.read(size))
            value=request(self.path.removeprefix("/api/"),d)
            self.send({"value":value})
        except (Exception,SystemExit) as exc:
            self.send({"error":str(exc)[:800]},code=400)

def main():
    parser=argparse.ArgumentParser()
    parser.add_argument("--dialog")
    parser.add_argument("--port",type=int,default=8769)
    parser.add_argument("--no-open",action="store_true")
    a=parser.parse_args()
    if a.dialog:
        local_dialog(a.dialog)
        return
    RUNS.mkdir(exist_ok=True,parents=True)
    url="http://127.0.0.1:"+str(a.port)+"/"
    try:
        server=ThreadingHTTPServer(("127.0.0.1",a.port),Handler)
    except OSError:
        print("Port in use. If the manager is already running, use "+url)
        if not a.no_open:
            webbrowser.open(url)
        return
    print("Complaint MI Manager  "+url+"  /  Keep this window running.",flush=True)
    if not a.no_open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        if busy() and ACTIVE:
            ACTIVE.control("stop")
    finally:
        server.server_close()

if __name__=="__main__":
    main()
