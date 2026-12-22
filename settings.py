"""Local settings, input validation and frozen run specifications."""
import csv
import hashlib
import importlib.util
import json
import os
import re
import sys
import time
import uuid
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent
if (sys.platform == "win32" and sys.version_info[:2] == (3,12) and sys.maxsize > 2**32
        and not importlib.util.find_spec("playwright") and (ROOT/"runtime_py312").is_dir()):
    import shutil
    node = shutil.which("node.exe")
    if node:
        os.environ.setdefault("PLAYWRIGHT_NODEJS_PATH", node)
        sys.path.append(str(ROOT/"runtime_py312"))
WF = ROOT / "workflows"
RUNS = Path(os.environ.get("MI_RUNS_DIR") or ROOT / "runs").resolve()
sys.path.insert(0, str(WF))
import generate_raw_complaint_productivity_suite_report_v2 as analysis
import generate_complaint_key_highlights_report as highlights
import generate_complaint_key_area_report as journeys
import generate_complaint_cpk_summary_report as cpk
import combine_complaint_reports as combine

MODULES = dict(highlights=highlights, journeys=journeys, cpk=cpk, analysis=analysis)
LABELS = dict(highlights="Key Highlights", journeys="Key Journeys", cpk="CpK Summary", analysis="Complaint Analysis")
NAMES = dict(highlights="complaint_key_highlights_config", journeys="complaint_key_area_config",
             cpk="complaint_cpk_summary_config", analysis="complaint_report_pages_v2")
INPUTS = [*MODULES, "raw", "active", "dictionary", "tracker", "highlights_reply", "journeys_reply", "analysis_reply"]
EXTRA = "bq-project bq-dataset bq-raw-table bq-active-customer-table bq-credentials https-proxy no-proxy playwright-user-data-dir file-input-selector upload-button-selector chat-input-selector send-selector response-selector".split()
DEFAULTS = dict(mode="demo", month="2026-06", snapshot="", sections=list(MODULES), pages=[],
                channel="msedge", ppt=False, merge=False, batch=0, adaptive=True, budget=8,
                attempts=3, upload_attempts=3, delay=3, timeout=240, classification_timeout=90,
                login_timeout=600, retries=2, recover=True, classification="", options={},
                source="csv", order=list(MODULES), **{k:"" for k in INPUTS})
EXAMPLES = {k:str(WF / (v+".example.json")) for k,v in NAMES.items()}
DEMO = {**EXAMPLES, "raw":str(ROOT / "demo" / "complaints.csv"), "active":str(ROOT / "demo" / "customers.csv")}

def read(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))

def write(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True,exist_ok=True)
    tmp = path.with_name("." + path.name + uuid.uuid4().hex[:8] + ".tmp")
    tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    for i in range(6):
        try:
            tmp.replace(path)
            return
        except PermissionError:
            if i == 5:
                raise
            time.sleep(0.08)

def digest(path):
    with Path(path).open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()

def fingerprint(data):
    return hashlib.sha256(json.dumps(data,sort_keys=True,ensure_ascii=False,default=str).encode()).hexdigest()

def code_id():
    files = [WF / (m.__name__ + ".py") for m in MODULES.values()]
    files += [WF / "generate_product_channel_analysis_pages_v2.py", *WF.glob("*AGENT_PROMPT*.md")]
    return fingerprint({p.name:digest(p) for p in files})

def installed(name):
    try:
        return importlib.util.find_spec(name) is not None
    except (ImportError,ValueError):
        return False

def required(value, suffix, label):
    p = Path(str(value).strip().strip('"')).expanduser()
    if not p.is_absolute():
        p = ROOT / p
    if p.suffix.lower() != suffix or not p.is_file():
        raise ValueError(f"{label} · 请指定有效的 {suffix} 文件")
    return str(p.resolve())

def catalog(path):
    spec = analysis.load_page_config(Path(required(path, ".json", LABELS["analysis"])))
    return [{"id":p["page_id"], "title":p["page_title"], "tracker":p.get("resolution_source")=="excel"}
            for p in spec["pages"]]

def default_settings():
    result = DEFAULTS.copy()
    for key, name in NAMES.items():
        p = ROOT / "configs" / (name+".json")
        if p.is_file():
            result[key] = str(p)
    if (ROOT / "configs/DATA_DIC.csv").is_file():
        result["dictionary"] = str(ROOT / "configs/DATA_DIC.csv")
    return result

def prepare(data, check_deps=True):
    cfg = {k:data.get(k,v) for k,v in DEFAULTS.items()}
    mode = cfg["mode"]
    if mode not in ("demo","preview","live","replay") or cfg["source"] not in ("csv","bigquery"):
        raise ValueError("运行模式或数据源无效")
    if mode=="demo":
        cfg.update(DEMO, source="csv", month="2026-06",snapshot="",tracker="",dictionary="",options={})
    if not re.fullmatch(r"20\d\d-(0[1-9]|1[0-2])",cfg["month"]):
        raise ValueError("报告月份应为 YYYY-MM")
    if cfg["snapshot"]:
        date.fromisoformat(cfg["snapshot"])
    if cfg["channel"] not in ("chrome","msedge","chromium"):
        raise ValueError("请选择浏览器")
    if cfg["classification"] and cfg["classification"] not in analysis.PS_ALLOWED_UPLOAD_CLASSIFICATIONS:
        raise ValueError("不支持的附件分级")
    if not isinstance(cfg["options"],dict) or set(cfg["options"])-set(EXTRA):
        raise ValueError("高级选项包含不支持的参数")
    if any(not isinstance(v,str) or "\0" in v for v in cfg["options"].values()):
        raise ValueError("高级参数值应为字符串")
    if set(cfg["order"])!=set(MODULES) or len(cfg["order"])!=4:
        raise ValueError("合并顺序需包含四个不同的板块")
    if not cfg["sections"] or set(cfg["sections"])-set(MODULES):
        raise ValueError("请至少选择一个板块")
    cfg["sections"]=[k for k in cfg["order"] if k in cfg["sections"]]
    if mode in ("preview","demo") and cfg["merge"]:
        raise ValueError("预览仅生成独立草稿，完整合并需使用正式运行或回复回放")
    for field, low, high in [("batch",0,38),("budget",1,39),("attempts",1,10),("upload_attempts",1,10),
            ("delay",0,90),("timeout",10,3600),("classification_timeout",5,600),
            ("login_timeout",30,3600),("retries",0,6)]:
        if type(cfg[field]) is not int or not low<=cfg[field]<=high:
            raise ValueError(f"{field} 必须为 {low}–{high} 的整数")
    selected = cfg["sections"]
    info = {}
    files = {}
    deps = set()
    notes = []
    def use(key, ext, label):
        cfg[key]=required(cfg[key],ext,label)
        files[key]=cfg[key]
    for key in selected:
        use(key,".json", LABELS[key])
        if mode=="live" and Path(cfg[key]).name.endswith(".example.json"):
            notes.append(LABELS[key]+" 的文件名含 example，请核对是否确为生产配置")
        p=Path(cfg[key])
        spec = analysis.load_page_config(p) if key=="analysis" else MODULES[key].load_config(p)
        stem=(spec.get("report") or spec).get("output_stem","report")
        if stem and not re.fullmatch(r"[\w.-]+",stem):
            raise ValueError("output_stem 必须为文件名，不能包含路径")
        info[key]=spec
        if mode=="replay" and key!="cpk":
            use(key+"_reply",".json",LABELS[key]+" 原始回复")
    if "analysis" in selected:
        spec=info["analysis"]
        wanted=set(cfg["pages"])
        if wanted:
            if wanted-{p["page_id"] for p in spec["pages"]}:
                raise ValueError("部分页面 ID 不在当前配置内，请重新选择")
            spec["pages"]=[p for p in spec["pages"] if p["page_id"] in wanted]
        if any(p.get("resolution_source")=="excel" for p in spec["pages"]):
            use("tracker",".xlsx","Resolution Tracker")
            deps.add("openpyxl")
        if not cfg["batch"]:
            cfg["batch"]=int(spec.get("report",{}).get("prompt_batch_max_pages") or 4)
            if cfg["batch"]<1:
                raise ValueError("配置批次上限必须大于零")
    if cfg["dictionary"]:
        use("dictionary",".csv","Data dictionary")
    elif any(k!="cpk" for k in selected):
        notes.append("未指定 DATA_DIC，按原流程使用 DOCX 和完整 Evidence CSV")
    if cfg["source"]=="csv":
        use("raw",".csv","Complaint raw data")
        with open(cfg["raw"],encoding="utf-8-sig",newline="") as stream:
            header={x.lower() for x in next(csv.reader(stream),[])}
        if not {"complaint_item_number","nr_china_nexus_indc"}<=header:
            raise ValueError("投诉 CSV 缺少 COMPLAINT_ITEM_NUMBER 或 nr_china_nexus_indc")
        needs_base=any(r.get("active_customer_source","bigquery")=="bigquery" and r.get("active_customer_column")
                       for r in info.get("cpk",{}).get("rows",[]))
        if "highlights" in selected or needs_base:
            use("active",".csv","Active customer")
        if "analysis" in selected:
            notes.append("Analysis 沿用原始 CSV 口径，请使用单一快照文件")
    else:
        deps.add("google.cloud.bigquery")
        notes.append("BigQuery 将在运行时连接并锁定快照")
    if mode=="live" and set(selected)-{"cpk"} or cfg["ppt"] or cfg["merge"]:
        deps.add("playwright.sync_api")
    if cfg["merge"]:
        notes.append("同模板直接合并，其他模板将使用桌面 PowerPoint")
    if check_deps:
        missing=[d for d in deps if not installed(d)]
        if missing:
            raise ValueError("当前 Python 环境缺少 "+", ".join(missing)+"。请参阅 README 的环境准备")
    for k in INPUTS:
        if k not in files:
            cfg[k]=""
    return cfg,info,files,notes

def counts(cfg,info):
    return {k:(len(info[k]["pages"]) if k=="analysis" else 2 if k=="cpk" else 1) for k in cfg["sections"]}

def check_current(spec):
    if code_id()!=spec["version"]:
        raise ValueError("业务代码或 Prompt 已变化，请新建运行，避免误用旧回复")
    for k,d in spec["hashes"].items():
        if digest(spec["config"][k])!=d:
            raise ValueError(f"{k} 文件已变化。请恢复相同输入或重新运行")

def freeze(data,root=None,check_deps=True):
    cfg, info, files, notes=prepare(data,check_deps)
    home = root or RUNS
    run=home / (cfg["month"]+"_"+time.strftime("%Y%m%d_%H%M%S")+"_"+uuid.uuid4().hex[:6])
    run.mkdir(parents=True,exist_ok=False)
    for key in cfg["sections"]:
        path=run/"inputs"/(key+".json")
        write(path,info[key] if key=="analysis" else read(files[key]))
        cfg[key]=str(path)
    hashes={k:digest(cfg[k]) for k in files}
    pages=[{"id":p["page_id"],"title":p["page_title"]} for p in info.get("analysis",{}).get("pages",[])]
    spec=dict(config=cfg,hashes=hashes,version=code_id(),pages=pages,counts=counts(cfg,info),notes=notes)
    write(run/"spec.json",spec)
    return run
