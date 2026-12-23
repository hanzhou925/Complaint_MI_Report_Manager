"""Persistent workflow coordinator. All report calculations live in workflows/."""
import csv
import json
import os
import re
import threading
import subprocess
import sys
import time
import traceback
import zipfile
from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
from pathlib import Path
from collections import defaultdict

from settings import (MODULES, LABELS, RUNS, WF, ROOT, analysis as v2, cpk, combine, check_current,
                      digest, fingerprint, read, write)
from suite import Session, Interrupted, ServiceUnavailable, origin
from native_merge import join

def compact_error(exc):
    return (str(exc) or type(exc).__name__)[:700]

def export_presentation(key,html,ppt,channel):
    # Keep headless browser/greenlet startup outside the controller and live SSO thread.
    cmd=[sys.executable,"-B",str(ROOT/"export_worker.py"),key,str(html),str(ppt),channel]
    try:
        r=subprocess.run(cmd,cwd=ROOT,env={**os.environ,"PYTHONUTF8":"1"},timeout=200,
                         capture_output=True,encoding="utf-8",errors="replace",
                         creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError("PPTX 导出超时，HTML 已保存，可单独重试导出") from exc
    if r.returncode:
        raise RuntimeError(f"PPTX 导出失败 ({r.returncode}) · "+(r.stderr or r.stdout)[-450:])

def slides(path):
    with zipfile.ZipFile(path) as archive:
        if archive.testzip() or "ppt/presentation.xml" not in archive.namelist():
            raise ValueError("Invalid PPTX")
        return len([n for n in archive.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)])

def verify_pair(html,ppt,count):
    if not html.is_file() or not html.stat().st_size:
        raise ValueError("HTML missing")
    if ppt is not None and slides(ppt)!=count:
        raise ValueError(f"{html.name} · PPT 页数与预期 {count} 不一致")

def merge_files(pairs,dest,title):
    dest.mkdir(parents=True,exist_ok=True)
    config=dest/"combine.json"
    write(config,dict(schema_version=1,title=title,output_stem="complaint_mi",
          sources=[{"html":str(h),"pptx":str(p)} for h,p in pairs]))
    html,ppt=dest/"complaint_mi.html",dest/"complaint_mi.pptx"
    method=join([p for h,p in pairs],ppt)
    write(dest/"merge_audit.json",dict(method=method,sources=[str(p) for h,p in pairs]))
    combine.render_combined_html(title=title,source_html_paths=[h for h,p in pairs],combined_pptx=ppt,output_html=html)
    verify_pair(html,ppt,sum(slides(p) for h,p in pairs))
    return html,ppt

def timestamp():
    return time.strftime("%H:%M:%S")

def new_state(path,spec):
    c=spec["config"]
    return dict(id=path.name,month=c["month"],mode=c["mode"],source=c["source"],snapshot=c["snapshot"],
         status="ready",suite="idle",message="",events=[],elapsed=0,round=0,created=time.time(),
         parts={k:dict(status="pending",count=n,done=0,seconds=0,error="",files={}) for k,n in spec["counts"].items()},
         pages=[dict(p,status="pending",attempts=0,error="") for p in spec["pages"]],combined={},error="",
         timings=[],merge=c["merge"],ppt=c["ppt"],total=sum(spec["counts"].values()))

class Coordinator:
    def __init__(self,path,session_class=Session):
        self.path=Path(path)
        self.spec=read(self.path/"spec.json")
        self.cfg=self.spec["config"]
        self.statefile=self.path/"status.json"
        self.state=read(self.statefile) if self.statefile.exists() else new_state(self.path,self.spec)
        self.lock=threading.RLock()
        self.ai_turn = threading.Condition(self.lock)
        self.ai_order = []
        self.paused=threading.Event()
        self.stop=threading.Event()
        self.data_lock=threading.Lock()
        self.shared=None
        self.session_class=session_class
        self.started=None
        self.elapsed=self.state["elapsed"]
        self.action="start"
        self.notify=lambda status: None

    def save(self):
        with self.lock:
            if self.started:
                self.state["elapsed"]=round(self.elapsed+time.monotonic()-self.started,1)
            write(self.statefile,self.state)

    def event(self,msg):
        with self.lock:
            events=self.state["events"]
            events.append([timestamp(),msg])
            del events[:-100]
            self.save()

    def suite_status(self,status,msg):
        with self.lock:
            previous = self.state.get("suite")
            self.state.update(suite=status,message=msg)
            self.event(msg)
            if status=="login" and previous!="login":
                self.notify("login")

    def part(self,key,**updates):
        with self.lock:
            self.state["parts"][key].update(updates)
            self.save()

    def control(self,action):
        with self.lock:
            if not self.started:
                raise ValueError("当前没有运行中的任务")
            if action=="stop":
                self.stop.set()
                self.paused.clear()
                self.state["status"]="stopping"
            elif not self.stop.is_set() and action=="pause":
                self.paused.set()
                self.state["status"]="paused"
            elif not self.stop.is_set() and action=="continue":
                self.paused.clear()
                self.state["status"]="running"
            self.save()

    def gate(self):
        while self.paused.is_set() and not self.stop.wait(.3):
            pass
        if self.stop.is_set():
            raise Interrupted("已停止，进度已保存")

    def wait(self,seconds):
        end=time.monotonic()+seconds
        while time.monotonic()<end:
            self.gate()
            self.stop.wait(.25)

    def prep_source(self):
        c=self.cfg
        if c["source"]!="bigquery":
            return
        opt=c["options"]
        def option(k,env,default):
            return opt.get(k) or os.environ.get(env) or default
        opt.update({"bq-project":option("bq-project","PROJECT",v2.DEFAULT_BQ_PROJECT),
                    "bq-dataset":option("bq-dataset","BQ_DATASET",v2.DEFAULT_BQ_DATASET),
                    "bq-raw-table":option("bq-raw-table","BQ_RAW_TABLE",v2.DEFAULT_BQ_RAW_TABLE),
                    "bq-active-customer-table":option("bq-active-customer-table","BQ_ACTIVE_CUSTOMER_TABLE",cpk.DEFAULT_BQ_ACTIVE_CUSTOMER_TABLE),
                    "bq-credentials":option("bq-credentials","GOOGLE_APPLICATION_CREDENTIALS",v2.DEFAULT_BQ_CREDENTIALS),
                    "https-proxy":option("https-proxy","HTTPS_PROXY",v2.DEFAULT_HTTPS_PROXY),
                    "no-proxy":option("no-proxy","NO_PROXY",v2.DEFAULT_NO_PROXY)})
        self.event("BigQuery · 正在核对数据源和快照")
        bq=cpk.setup_bigquery(opt["bq-credentials"],opt["https-proxy"],opt["no-proxy"])
        table=".".join(opt["bq-"+n] for n in ("project","dataset","raw-table"))
        _,snapshot=cpk.resolve_bigquery_months(bq.Client(project=opt["bq-project"]),bq,table,c["month"],c["snapshot"] or None)
        c["snapshot"]=snapshot
        self.state["snapshot"]=snapshot
        write(self.path/"spec.json",self.spec)
        self.event("BigQuery · 已锁定快照 "+snapshot)

    def complaints(self,**kwargs):
        with self.data_lock:
            if self.shared is None:
                start=time.monotonic()
                self.shared=cpk.read_bigquery_complaints(**kwargs)
                self.event(f"共享投诉数据已读取 · {time.monotonic()-start:.1f}s")
            return self.shared

    def valid_outputs(self,key):
        part=self.state["parts"][key]
        if not part["files"].get("html"):
            return False
        return all((self.path/v).is_file() and digest(self.path/v)==part.get("digests",{}).get(k)
                   for k,v in part["files"].items())

    def await_ai(self, key):
        # Each selected section has exactly one worker. Its reservation spans
        # all its batches, corrections and validation, including the gaps.
        announced = False
        while True:
            self.gate()
            with self.ai_turn:
                if self.stop.is_set() or self.paused.is_set():
                    continue
                if self.state["suite"] == "blocked":
                    raise ServiceUnavailable("前序板块已中断，本板块尚未调用 Productivity Suite，等待续跑")
                if not self.ai_order or self.ai_order[0] == key:
                    self.part(key, status="ai")
                    return
                if not announced:
                    self.part(key, status="queued")
                    self.event(LABELS[key]+" · AI 排队中，等待前序板块完成")
                    announced = True
                self.ai_turn.wait(timeout=0.25)

    def release_ai(self, key):
        with self.ai_turn:
            if key in self.ai_order:
                self.ai_order.remove(key)
                self.ai_turn.notify_all()

    def process(self, key):
        try:
            self._process(key)
        finally:
            # Also release a skipped, failed, interrupted or cached section.
            self.release_ai(key)

    def _process(self,key):
        part=self.state["parts"][key]
        if self.action!="rebuild" and part["status"]=="done" and self.valid_outputs(key):
            self.event(LABELS[key]+" · 保留已完成的报告")
            return
        t=time.monotonic()
        try:
            self.gate()
            worker=Worker(self,key)
            if self.action!="rebuild" and part["status"]=="export_failed" and self.valid_outputs(key):
                html=self.path/part["files"]["html"]
                self.event(LABELS[key]+" · 仅重试导出")
            else:
                self.part(key,status="computing",error="",files={},done=sum(p["status"]=="done" for p in self.state["pages"]) if key=="analysis" else 0)
                self.event(LABELS[key]+" · 正在计算")
                html=worker.generate()
                verify_pair(html,None,part["count"])
                self.part(key,files={"html":str(html.relative_to(self.path))},digests={"html":digest(html)},status="rendered")
            # HTML has been validated. A separate offline PPT export need not
            # hold up the next section's login or upload.
            self.release_ai(key)
            if self.cfg["ppt"] or self.cfg["merge"]:
                self.part(key,status="exporting")
                self.gate()
                ppt=html.with_suffix(".pptx")
                export_presentation(key,html,ppt,self.cfg["channel"])
                verify_pair(html,ppt,part["count"])
                self.part(key,files={**part["files"],"pptx":str(ppt.relative_to(self.path))},
                          digests={**part["digests"],"pptx":digest(ppt)})
            self.part(key,status="done",done=part["count"],error="")
            self.event(LABELS[key]+" · 完成")
        except Interrupted as exc:
            self.part(key,status="waiting",error=compact_error(exc))
        except (Exception,SystemExit) as exc:
            reason=compact_error(exc)
            self.part(key,status="export_failed" if part["status"]=="exporting" else "failed",error=reason)
            (self.attempt/(key+"_error.txt")).write_text(traceback.format_exc(),encoding="utf-8")
            self.event(LABELS[key]+" · "+reason[:160])
        finally:
            self.part(key,seconds=round(time.monotonic()-t,1))

    def merge(self):
        if any(v["status"]!="done" or not self.valid_outputs(k) for k,v in self.state["parts"].items()):
            raise ValueError("仍有缺页、失败项或输出发生变化，未合并")
        pairs=[]
        for key in self.cfg["sections"]:
            files=self.state["parts"][key]["files"]
            pairs.append((self.path/files["html"],self.path/files["pptx"]))
        self.event("正在合并并核对可编辑 PPTX")
        html,ppt=merge_files(pairs,self.attempt/"combined","Monthly Complaint Management Report · "+self.cfg["month"])
        self.state["combined"]={"html":str(html.relative_to(self.path)),"pptx":str(ppt.relative_to(self.path))}

    def execute(self,action="start"):
        self.action=action
        self.started=time.monotonic()
        s=self.state
        s.update(status="running",round=s["round"]+1,error="",suite="idle",message="",combined={})
        self.attempt=self.path/("a%03d"%s["round"])
        self.attempt.mkdir(parents=True,exist_ok=True)
        self.session=self.session_class(self)
        if action != "combine":
            for part in s["parts"].values():
                if part["status"] in {"computing","waiting","queued","ai","exporting"}:
                    part.update(status="pending",error="")
        self.event(f"第 {s['round']} 次运行 · {action}")
        try:
            if action!="combine":
                check_current(self.spec)
                if any((p["status"] not in ("done","export_failed") or not self.valid_outputs(k) or action=="rebuild")
                       and not (k=="analysis" and (self.path/"checkpoints"/k/"prepared.json").is_file())
                       and not (action=="rebuild" and (self.path/"checkpoints"/k/"render.json").is_file())
                       for k,p in s["parts"].items()):
                    self.prep_source()
                keys = [k for k in self.cfg["sections"] if k in s["parts"]]
                live = self.cfg["mode"] == "live" and action != "rebuild"
                self.ai_order = [k for k in keys if k != "cpk"] if live else []
                if self.ai_order:
                    self.event("AI 顺序 · " + " → ".join(LABELS[k] for k in self.ai_order))
                # One slot per selected live section so a queued worker cannot
                # prevent an earlier workflow or CpK from running.
                with ThreadPoolExecutor(max_workers=max(1,len(keys)) if live else 2,thread_name_prefix="report") as pool:
                    jobs=[pool.submit(self.process,k) for k in keys]
                    for job in jobs:
                        job.result()
                self.gate()
                if any(p["status"]!="done" for p in s["parts"].values()):
                    s["status"]="interrupted" if any(p["status"]=="waiting" for p in s["parts"].values()) else "incomplete"
                    return
            if self.cfg["merge"] or action=="combine":
                self.merge()
            s["status"]="draft" if self.cfg["mode"] in ("preview","demo") else "completed"
        except Interrupted:
            s["status"]="interrupted"
        except (Exception,SystemExit) as exc:
            s.update(status="incomplete",error=compact_error(exc))
            (self.attempt/"error.txt").write_text(traceback.format_exc(),encoding="utf-8")
        finally:
            self.session.close()
            self.shared=None
            with self.lock:
                s["elapsed"]=round(self.elapsed+time.monotonic()-self.started,1)
                self.started=None
                if s["suite"]!="blocked":
                    s.update(suite="idle",message="")
                self.event("已保存运行记录 · "+s["status"])

class Worker:
    def __init__(self,run,key):
        self.run=run
        self.key=key
        self.cfg=run.cfg
        self.label=LABELS[key]
        self.dest=run.attempt/("pages" if key=="analysis" else key)
        self.dest.mkdir(exist_ok=True)
        self.cache=run.path/"checkpoints"/key
        self.cache.mkdir(parents=True,exist_ok=True)
        self.page_map={p["id"]:p for p in run.state["pages"]}
        self.complaints=run.complaints
        self.prefix={"inputs":run.spec["hashes"],"code":run.spec["version"],"month":self.cfg["month"],"snapshot":self.cfg["snapshot"]}
        self.count=0
        self.did_send=False

    def generate(self):
        c=self.cfg
        key=self.key
        args=["--report-month",c["month"],"--page-config" if key=="analysis" else "--config",c[key],
              "--output-dir" if key=="cpk" else "--out-dir",str(self.dest)]
        if c["source"]=="bigquery":
            args+=["--from-bigquery"]
        else:
            args+=["--raw-file",c["raw"]]
            if key in ("highlights","cpk") and c["active"]:
                args+=["--active-customer-file",c["active"]]
        if c["snapshot"]:
            args+=["--image-mth-dt",c["snapshot"]]
        for option,value in c["options"].items():
            if not value or option=="bq-active-customer-table" and key not in ("cpk","highlights"):
                continue
            if key=="cpk" and not option.startswith("bq-") and option not in ("https-proxy","no-proxy"):
                continue
            args+=["--"+option+"="+value]
        if key=="analysis":
            args+=["--prompt-batch-max-pages",str(c["batch"])]
            if c["tracker"]:
                args+=["--resolution-file",c["tracker"]]
        if key!="cpk":
            args+=["--data-dic",c["dictionary"]]
            if c["mode"]=="live":
                args+=["--use-productivity-suite","--browser-channel",c["channel"],
                    "--response-timeout",str(c["timeout"]),"--upload-max-attempts",str(c["upload_attempts"]),
                    "--upload-retry-delay",str(c["delay"]),"--classification-timeout",str(c["classification_timeout"]),
                    "--productivity-response-max-attempts",str(c["attempts"])]
                if c["classification"]:
                    args+=["--upload-classification",c["classification"]]
            elif c["mode"]=="replay":
                args+=["--summary-json",c[key+"_reply"]]
        render_proof=self.cache/"render.json"
        if self.run.action=="rebuild" and key!="analysis" and render_proof.is_file():
            info=read(render_proof)
            path=self.run.path/info["path"]
            if not path.resolve().is_relative_to(self.run.path) or digest(path)!=info["hash"]:
                raise ValueError("本地排版输入发生变化，已停止重建")
            payload=read(path)
            v2.render_locked(MODULES[key].render_html,payload,self.dest/info["html"])
            write(self.dest/path.name,payload)
            self.run.event(self.label+" · 使用已保存的排版数据")
        else:
            MODULES[key].main(args,manager=self)
        html,=self.dest.glob("*.html")
        if key!="analysis":
            pattern={"cpk":"*_metrics_*.json","highlights":"*_metrics_*.json","journeys":"*_report.json"}[key]
            payload_path,=self.dest.glob(pattern)
            write(render_proof,dict(path=str(payload_path.relative_to(self.run.path)),hash=digest(payload_path),html=html.name))
        if key=="analysis":
            audit,=self.dest.glob("*_raw_validation_*.json")
            records=read(audit)
            if [p["page_id"] for p in records]!=list(self.page_map):
                raise ValueError("页面顺序或数量不匹配")
            if c["mode"] in ("live","replay") and any(not r["passed"] for r in records):
                raise ValueError("存在未通过原始 Summary 检查的页面，详见 validation JSON")
            for page in self.page_map.values():
                page.update(status="done",error="")
        if c["mode"] in ("preview","demo"):
            text=html.read_text(encoding="utf-8")
            text=re.sub(r"(<body[^>]*>)",r'\1<div style="background:#fff0c9;padding:10px;text-align:center;color:#704600;font:bold 14px Arial">DRAFT · OFFLINE PREVIEW · NO AI RESPONSE</div>',text,count=1,flags=re.I)
            html.write_text(text,encoding="utf-8")
            html=html.rename(html.with_name("DRAFT_"+html.name))
        return html

    def wording_input(self,explicit,package,csv_path,targets):
        self.run.gate()
        self.word_key=fingerprint([self.prefix,package,digest(csv_path)])
        if not explicit and self.cfg["mode"]=="live":
            path=self.cache/"response.json"
            if path.exists() and (self.cache/"signature.json").exists():
                if read(self.cache/"signature.json")==[self.word_key,digest(path)]:
                    self.run.event(self.label+" · 已复用通过校验的回复")
                    return str(path)
            if targets and self.run.action=="rebuild":
                raise ValueError("没有可复用的有效回复，重建模式不会发送新请求")
        return explicit

    def wording_done(self,reply):
        path=self.cache/"response.json"
        write(path,reply)
        write(self.cache/"signature.json",[self.word_key,digest(path)])

    def store_prepared(self,payloads,evidence):
        # Preserve the pre-review payloads and the exact CSV order used by the first attempt.
        write(self.cache/"targets.json",payloads)
        write(self.cache/"prepared.json",dict(input=fingerprint(self.prefix),targets=digest(self.cache/"targets.json"),
              evidence=str(evidence.relative_to(self.run.path)),sha256=digest(evidence)))

    def load_prepared(self):
        meta=self.cache/"prepared.json"
        if not meta.is_file():
            return None
        saved=read(meta)
        evidence=self.run.path/saved["evidence"]
        path=self.cache/"targets.json"
        if (not evidence.resolve().is_relative_to(self.run.path) or saved["input"]!=fingerprint(self.prefix)
                or saved["sha256"]!=digest(evidence) or saved["targets"]!=digest(path)):
            raise ValueError("初始输入或证据已改变，请勿混合不同版本。请新建运行")
        self.run.event("Analysis · 使用本次运行已冻结的 Python 计算和 Evidence")
        return read(path),evidence

    def subset_evidence(self,source,payloads,out):
        ids={p["page_id"] for p in payloads}
        typed=any(p.get("show_regulatory_upheld_cases") for p in payloads)
        extra={"evidence_type","complaint_ref_number","regulatory_keyword_field_text"}
        with source.open(encoding="utf-8-sig",newline="") as data,out.open("w",encoding="utf-8-sig",newline="") as target:
            rows=csv.DictReader(data)
            writer=csv.DictWriter(target,fieldnames=[k for k in rows.fieldnames if typed or k not in extra],extrasaction="ignore")
            writer.writeheader()
            for row in rows:
                if row["page_id"] in ids:
                    writer.writerow(row)

    def restore_pages(self,payloads,evidence):
        self.run.gate()
        self.sizes=defaultdict(int)
        csv.field_size_limit(max(csv.field_size_limit(),20_000_000))
        with evidence.open(encoding="utf-8-sig",newline="") as stream:
            for row in csv.DictReader(stream):
                self.sizes[row["page_id"]]+=sum(len((s or "").encode())+4 for s in row.values())
        self.signatures={}
        saved={}
        evidence_hash=digest(evidence)
        for p in payloads:
            pid=p["page_id"]
            self.signatures[pid]=fingerprint([self.prefix,p,evidence_hash])
            path=self.page_file(pid)
            if path.exists():
                try:
                    item=read(path)
                    reply=item["page"]
                    if (item["input"]==self.signatures[pid] and item["output"]==fingerprint(reply)
                            and reply["page_id"]==pid and not v2.validate_productivity_journey_contract(
                                {"pages":[deepcopy(reply)]},[deepcopy(p)])):
                        saved[pid]=reply
                except (KeyError,ValueError,TypeError):
                    pass
            self.page_map[pid].update(status="done" if pid in saved else "pending",error="")
        self.run.part(self.key,done=len(saved))
        self.run.event(f"Analysis · 复用 {len(saved)}/{len(payloads)} 页")
        if self.run.action=="rebuild" and len(saved)<len(payloads):
            raise ValueError("页面回复不全，重建模式不会自动调用 AI")
        return saved

    def page_file(self,pid):
        return self.cache/(fingerprint(pid)[:24]+".json")

    def batches(self,payloads,size,saved,attempts):
        pending=[p for p in payloads if p["page_id"] not in saved]
        limit=self.cfg["budget"]*1024*1024
        for group in v2.productivity_page_batches(pending,size):
            batch=[]
            volume=0
            for p in group:
                n=self.sizes[p["page_id"]]
                if batch and self.cfg["adaptive"] and volume+n>limit:
                    yield batch
                    volume=0
                    batch=[]
                batch.append(p)
                volume+=n
            if batch:
                yield batch
        missed=[p for p in pending if p["page_id"] not in saved]
        if self.cfg["recover"] and attempts>1 and missed:
            self.run.event(f"Failed Queue · 开始逐页补跑 {len(missed)} 页")
            for p in missed:
                self.run.gate()
                yield [p]

    def begin_batch(self,ids):
        self.run.gate()
        self.run.event("Analysis · "+" / ".join(ids))

    def manifest(self,path,items):
        write(path,items)

    def commit_pages(self,items,saved):
        for pid,page in items.items():
            write(self.page_file(pid),dict(input=self.signatures[pid],output=fingerprint(page),page=page))
            saved[pid]=page
            with self.run.lock:
                self.page_map[pid].update(status="done",error="")
                self.run.part(self.key,done=len(saved))
        if items:
            self.run.event(f"Analysis · 已保存 {len(saved)}/{len(self.page_map)} 页")

    def fail_page(self,pid,issues):
        item=self.page_map[pid]
        if item["status"]!="failed":
            item.update(status="failed",error=" · ".join(issues)[:600])
            self.run.event("Failed Queue · "+pid)

    def finish_pages(self,payloads,saved):
        missing=[p["page_id"] for p in payloads if p["page_id"] not in saved]
        if missing:
            raise ValueError("仍有页面未通过校验，请重试失败项 · "+", ".join(missing))
        return [saved[p["page_id"]] for p in payloads]

    def final_response(self,result):
        write(self.dest/"validated_response.json",result)

    def ask(self,client,prompt,files,ids):
        self.run.gate()
        if self.run.action=="rebuild":
            raise ValueError("重建不会提交任何 AI 请求")
        self.run.await_ai(self.key)
        self.count+=1
        for pid in ids or []:
            item=self.page_map[pid]
            item.update(status="retrying" if item["attempts"] else "running",attempts=item["attempts"]+1)
        start=time.monotonic()
        try:
            result=self.run.session.request(self,client,prompt,files,ids)
            (self.dest/f"reply_{self.count:03d}.txt").write_text(result,encoding="utf-8")
            return result
        finally:
            with self.run.lock:
                self.run.state["timings"].append(dict(section=self.key,pages=ids or [],seconds=round(time.monotonic()-start,1)))
                self.run.save()

    def uploaded(self,i,total,page):
        self.run.gate()
        self.poll(page)
        self.run.suite_status("upload",f"{self.label} · 已上传并确认 {i}/{total}")

    def before_send(self,page,chat,prompt):
        self.run.gate()
        self.poll(page)
        value=self.current_client._locator_text(chat)
        if " ".join(value.split())!=" ".join(prompt.split()):
            raise ValueError("输入内容与当前 Prompt 不一致，取消发送")
        self.did_send=True

    def sent(self):
        self.run.suite_status("waiting",self.label+" · 等待 Productivity Suite 回复")

    def poll(self,page):
        if origin(page.url)!=origin(self.current_client.url) or page.locator("input[type=password]:visible").count():
            raise ServiceUnavailable("登录已失效，请检查登录后续跑")
        if self.run.stop.is_set() and not self.did_send:
            self.run.gate()

    def complete(self,text,ids):
        if ids is not None:
            return True
        try:
            data=v2.extract_json_object(text)
            return ("highlights" if self.key=="highlights" else "rows") in data or "error" in data
        except (TypeError,ValueError):
            return False

    def timed_out(self,page,texts):
        self.run.event(self.label+" · 等待超时，保留已有回复并检查生成状态")
        if page.locator('[aria-busy="true"]:visible, button[aria-label*="Stop generating"]:visible, button[aria-label*="停止生成"]:visible').count():
            raise ServiceUnavailable("超时后原对话仍在生成，请核对后再续跑")
