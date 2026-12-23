"use strict";
const $=id=>document.getElementById(id);
const token=document.querySelector('meta[name="token"]').content;
const names={highlights:"Key Highlights",journeys:"Key Journeys",cpk:"CpK Summary",analysis:"Complaint Analysis"};
const modes={demo:"离线示例",preview:"无 AI 预览",live:"正式运行",replay:"回复回放"};
const labels={prompt:"填写及核对 Prompt",held:"等待续跑",queued:"AI 排队中",checking:"等待对话框",ready:"准备中",idle:"待命",pending:"等待",computing:"计算中",ai:"AI 处理",rendered:"已生成",exporting:"导出中",failed:"待重试",export_failed:"导出失败",retrying:"重试中",running:"运行中",done:"已完成",completed:"已完成",draft:"预览完成",incomplete:"未完成",interrupted:"已中断",paused:"已暂停",stopping:"正在停止",login:"等待登录",blocked:"需要处理",waiting:"等待回复",opening:"建立会话",upload:"上传中",retry:"重连中"};
const paths={folder:"M3 6h7l2 2h9v12H3z M3 9V4h7l2 2",rotate:"M4 11a8 8 0 1 1 2 7M4 5v6h6",layers:"M12 3 2 8l10 5 10-5zM2 12l10 5 10-5M2 16l10 5 10-5",sliders:"M4 7h4m4 0h8M4 17h9m4 0h3M8 4h4v6H8zM13 14h4v6h-4z",chevron:"m6 9 6 6 6-6",check:"m6 12 4 4 8-9M22 12a10 10 0 1 1-4-8",lock:"M5 10h14v11H5zM8 10V7a4 4 0 0 1 8 0v3M12 14v3",clock:"M12 7v5l4 2M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0",play:"M6 4v16l14-8z",up:"m6 14 6-6 6 6",down:"m6 10 6 6 6-6"};
const icon=k=>'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="'+paths[k]+'"/></svg>';
document.querySelectorAll("[data-icon]").forEach(e=>e.innerHTML=icon(e.dataset.icon));
const esc=x=>String(x??"").replace(/[&<>"']/g,m=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[m]));
let cfg,pages=[],options=[],demo=[],view="setup",current,run,active,last,hist=[],checked=false,waitTimer,polling=false;
const fields="mode month source snapshot channel classification batch attempts timeout login_timeout upload_attempts delay classification_timeout retries budget adaptive recover ppt merge".split(" ");
const fileFields=[...Object.keys(names),"raw","active","dictionary","tracker","highlights_reply","journeys_reply","analysis_reply"];
async function api(action,data={}){
  const response=await fetch("/api/"+action,{method:"POST",headers:{"X-MI-Token":token,"Content-Type":"application/json"},body:JSON.stringify(data)});
  const d=await response.json(); if(!response.ok) throw new Error(d.error||"请求失败");return d.value;
}
function toast(msg){$("toast").textContent=msg;$("toast").hidden=false;clearTimeout(waitTimer);waitTimer=setTimeout(()=>$("toast").hidden=true,7500)}
window.addEventListener("unhandledrejection",e=>{toast(e.reason?.message||"无法连接本地服务");e.preventDefault()});
function tag(s){const type=["done","completed","ready"].includes(s)?"ok":["failed","incomplete","blocked","export_failed"].includes(s)?"bad":["held","queued","checking","draft","paused","waiting","interrupted","login","retrying"].includes(s)?"warn":"";
  return '<span class="pill '+type+'">'+esc(labels[s]||s)+'</span>'}
function button(act,label,cls="",data=""){return '<button class="'+cls+'" data-op="'+act+'" data-key="'+esc(data)+'">'+esc(label)+'</button>'}
function field(key,label,type="json"){return '<div class="path" id="path_'+key+'"><label>'+esc(label)+'<input id="'+key+'" value="'+esc(cfg[key])+'" placeholder="粘贴完整路径或浏览文件" spellcheck="false"></label><button data-op="browse" data-key="'+key+'" data-type="'+type+'">'+icon("folder")+'浏览</button></div>'}
function build(){
  for(const k of fields){const el=$(k); if(el.type==="checkbox")el.checked=cfg[k];else el.value=cfg[k]}
  $("options").innerHTML=options.map(o=>'<label>'+esc(o)+'<input id="opt_'+o+'" value="'+esc(cfg.options[o])+'"></label>').join("");
  $("sources").innerHTML=field("raw","Complaint data · CSV","csv")+field("active","Active customers · CSV","csv");
  $("sections").innerHTML=cfg.order.map((k,i)=>'<div class="section" id="sec_'+k+'"><div class="row"><label class="toggle"><input type="checkbox" id="use_'+k+'" '+(cfg.sections.includes(k)?"checked":"")+'>'+names[k]+' <span id="count_'+k+'"></span></label><span class="pill '+(k==="cpk"?"":"ok")+'">'+(k==="cpk"?"Python":"Python + AI")+'</span><button class="arrow" aria-label="上移 '+names[k]+'" data-op="up" data-key="'+k+'">'+icon("up")+'</button><button class="arrow" aria-label="下移 '+names[k]+'" data-op="down" data-key="'+k+'">'+icon("down")+'</button></div>'+field(k,"配置 · JSON")+(k==="cpk"?"":field(k+"_reply","原始 AI 回复 · JSON"))+'</div>').join("");
  $("extras").innerHTML=field("tracker","Resolution Tracker · XLSX（仅本地）","xlsx")+field("dictionary","Data Dictionary · 可选","csv");
  $("analysis").addEventListener("change",loadPages);$("use_analysis").addEventListener("change",()=>{if($("use_analysis").checked&&!pages.length)loadPages()});
  refresh();
}
function collect(){
  for(const k of fields){const el=$(k);cfg[k]=el.type==="checkbox"?el.checked:el.type==="number"?Number(el.value):el.value}
  for(const k of fileFields)cfg[k]=$(k).value.trim();
  cfg.sections=cfg.order.filter(k=>$("use_"+k).checked);
  cfg.options=Object.fromEntries(options.map(o=>[o,$("opt_"+o).value.trim()]).filter(x=>x[1]));
  cfg.pages=pages.filter((p,i)=>$("pg_"+i)?.checked).map(p=>p.id);
  return cfg
}
function refresh(){
  collect();const demoMode=cfg.mode==="demo",draft=demoMode||cfg.mode==="preview",has=k=>cfg.sections.includes(k);
  if(draft)$("merge").checked=false;
  $("merge").disabled=draft;
  if($("merge").checked)$("ppt").checked=true;
  $("ppt").disabled=$("merge").checked;
  for(const k of ["month","snapshot","source"])$(k).disabled=demoMode;
  $("sources").hidden=demoMode||cfg.source!=="csv";
  $("path_active").hidden=!has("highlights")&&!has("cpk");
  $("modeHint").textContent={demo:"使用 2026 年 6 月合成数据与 3 个示例分析页，不连接 BigQuery 或 Productivity Suite。",preview:"仅计算指标与检查版式，不调用 AI。所有结果将标记为草稿。",live:"按所选配置上传证据和提示文档。需要时请在浏览器中完成公司登录。",replay:"选择原始 AI 回复 JSON。Analysis 需要包含 pages 的完整回复，不能使用展示用 summaries。"}[cfg.mode];
  $("pagePicker").hidden=!has("analysis");
  $("extras").hidden=demoMode||!cfg.sections.some(k=>k!=="cpk");
  $("path_tracker").hidden=!has("analysis");
  $("pageCount").textContent=pages.length?"已选择 "+cfg.pages.length+" / "+pages.length+" 个分析页":"加载 Analysis 配置后可选页";
  $("choosePages").disabled=!pages.length;
  $("selectAll").textContent=cfg.sections.length===4?"取消全选":"选择全部";
  for(const k of cfg.order){
    $("path_"+k).hidden=demoMode||!has(k);
    if(k!=="cpk")$("path_"+k+"_reply").hidden=cfg.mode!=="replay"||!has(k);
    $("sec_"+k).querySelector('[data-op=up]').disabled=cfg.order[0]===k;
    $("sec_"+k).querySelector('[data-op=down]').disabled=cfg.order[3]===k;
  }
  const n=k=>k==="analysis"?cfg.pages.length:k==="cpk"?2:1;
  cfg.order.forEach(k=>$("count_"+k).textContent=n(k)?n(k)+(n(k)>1?" pages":" page"):"");
  $("nParts").textContent=cfg.sections.length;
  $("nPages").textContent=has("analysis")&&!pages.length?"—":cfg.sections.reduce((a,k)=>a+n(k),0);
  $("recap").innerHTML=cfg.sections.map(k=>'<div class="row"><span>'+names[k]+'</span><b>'+(n(k)||"—")+'</b></div>').join("");
  $("typeTag").textContent=modes[cfg.mode];
  $("formatHint").textContent=draft?"草稿可单独导出。正式合并须先通过校验。":"同模板报告在本机直接合并，保留可编辑图表和各板块文件。";
  $("startLabel").textContent=demoMode?"运行离线示例":cfg.mode==="preview"?"生成预览":cfg.sections.length===4&&cfg.pages.length===pages.length?"运行全部板块":"运行所选内容";
  $("start").disabled=!!active||!cfg.sections.length||has("analysis")&&!cfg.pages.length;
  $("reportCheck").hidden=true
}
async function loadPages(){
  pages=[];$("checks").innerHTML="";$("pageList").hidden=true;
  if(!$("use_analysis").checked){refresh();return}
  const path=$("analysis").value.trim(),mode=$("mode").value;
  try{const result=mode==="demo"?demo:path?await api("pages",{path}):[];
    if(!$("use_analysis").checked||mode!==$("mode").value||path!==$("analysis").value.trim())return;
    pages=result;
    $("checks").innerHTML=pages.map((p,i)=>'<label class="toggle"><input type="checkbox" id="pg_'+i+'" checked>'+esc(p.title)+' <small>'+esc(p.id)+'</small>'+(p.tracker?'<span class="pill">Excel</span>':'')+'</label>').join("");
  }finally{refresh()}
}
function switchMode(){
  if($("mode").value==="demo"){
    $("month").value="2026-06";$("source").value="csv";$("snapshot").value="";
  }else if(cfg.mode==="demo"){
    $("month").value="";$("source").value="bigquery";
  }
  refresh();loadPages();
}
function show(tab){
  view=tab;
  for(const k of ["setup","monitor","history"])$(k).hidden=tab!==k;
  document.querySelectorAll("[data-tab]").forEach(b=>b.classList.toggle("selected",b.dataset.tab===tab));
  window.scrollTo(0,0);
  if(tab==="history")fetchHistory();
  if(tab==="monitor")poll();
  if(tab==="setup")refresh()
}
function setHistory(rows){
  hist=rows;
  last=hist.find(h=>["interrupted","incomplete"].includes(h.status));
  $("resumeLast").hidden=!last||!!active;
  $("historyList").innerHTML=rows.map(h=>'<div class="row historyRow"><div><strong>'+esc(h.month)+' · '+esc(modes[h.mode])+' · '+h.total+' 页</strong><div class="help">'+new Date(h.created*1000).toLocaleString()+'</div></div><div class="flex">'+tag(h.status)+button("view","查看","",""+h.id)+'</div></div>').join("")||'<div class="empty">运行后，可在这里查看报告、续跑或重新导出。</div>';
}
async function fetchHistory(){setHistory(await api("history"))}
const clock=n=>[Math.floor(n/3600),Math.floor(n/60)%60,Math.floor(n)%60].map(i=>String(i).padStart(2,"0")).join(":");
function output(files){return '<div class="buttons">'+Object.entries(files).map(([k,p])=>button("open","打开 "+k.toUpperCase(),"text",p)).join("")+'</div>'}
function render(){
 const s=run;if(!s)return;
 $("empty").hidden=true;$("live").hidden=false;
 $("title").textContent=s.month+" · "+modes[s.mode];
 let a=button("open","运行目录");
 if(s.id===active){a+=s.status==="paused"?button("continue","继续","primary"):button("pause","暂停");a+=button("stop","停止并保存")}
 else if(!active){
   if(["incomplete","interrupted"].includes(s.status))a+=button("resume","断点续跑","primary")+button("retry","仅重试失败项");
   if(["draft","completed"].includes(s.status))a+=button("rebuild","重新生成 HTML / PPT");
   if(!["demo","preview"].includes(s.mode)&&Object.values(s.parts).every(p=>p.files.pptx))a+=button("combine","仅重新合并")
 }
 if($("actions").innerHTML!==a)$("actions").innerHTML=a;
 const done=Object.values(s.parts).reduce((n,p)=>n+p.done,0);
 $("overall").textContent=done+" / "+s.total+" 页 · "+Math.floor(100*done/s.total)+"%";
 $("badge").innerHTML=tag(s.status);$("fill").style.width=100*done/s.total+"%";
 $("elapsed").textContent="已用时 "+clock(s.elapsed)+"  ·  第 "+s.round+" 次运行";
 const samples=s.timings.filter(t=>t.pages.length),n=samples.reduce((a,t)=>a+t.pages.length,0),rest=s.pages.filter(p=>p.status!=="done").length;
 $("eta").textContent=active===s.id&&n&&rest?"预估 Analysis AI 剩余 "+clock(rest*samples.reduce((a,t)=>a+t.seconds,0)/n):"已记录 "+s.timings.length+" 次 AI 处理尝试";
 $("connection").innerHTML='<span class="pill">'+esc(s.source==="csv"?"CSV":"BigQuery")+' · '+esc(s.snapshot||"文件快照")+'</span>'+(s.mode==="live"?"Productivity Suite "+tag(s.suite):"未调用 Productivity Suite")+" "+esc(s.message);
 const msg=s.error||(["login","checking","blocked"].includes(s.suite)?s.message:"")||(s.status==="draft"?"离线预览，仅供核对数值和版式。":s.status==="incomplete"?"部分任务未完成，已保存其他可用结果。":s.status==="paused"?"暂停已请求。正在处理的回复会先保存，之后不再发新请求。":"");
 $("notice").hidden=!msg;$("notice").textContent=msg;$("notice").className="note "+(s.error?"bad":"warn");
 $("partRows").innerHTML=Object.entries(s.parts).map(([k,p])=>'<div class="part"><div class="row"><strong>'+names[k]+'</strong><small>'+p.done+" / "+p.count+' 页</small>'+tag(p.status==="waiting"?"held":p.status)+'</div>'+output(p.files)+(p.error?'<div class="error">'+esc(p.error)+'</div>':"")+'</div>').join("")+(s.merge||s.combined.html?'<div class="part"><div class="row"><strong>合并报告</strong>'+tag(s.combined.html?"done":"pending")+'</div>'+output(s.combined)+'</div>':"");
 $("analysisPanel").hidden=!s.pages.length;
 const f=$("filter").value;
 $("failedQueue").textContent="待重试 "+s.pages.filter(p=>p.status==="failed").length+" 页 · 合格页已单独保存";
 $("pageRows").innerHTML=s.pages.filter(p=>f==="all"||f===p.status||f==="pending"&&p.status!=="done").map(p=>'<div class="part"><div class="row"><strong>'+esc(p.title)+'</strong><small>'+p.attempts+' 次请求</small>'+tag(p.status)+'</div><small>'+esc(p.id)+'</small>'+(p.error?'<div class="error">'+esc(p.error)+'</div>':"")+'</div>').join("")||'<p class="help">没有符合条件的页面</p>';
 $("events").innerHTML=s.events.slice().reverse().map(e=>'<div><time>'+esc(e[0])+'</time>'+esc(e[1])+'</div>').join("")
}
async function poll(){
  if(!current||polling)return;
  polling=true;const id=current;
  try{const d=await api("status",{id});
    if(id!==current)return;
    let finished=active&&!d.active;
    active=d.active;run=d.run;
    $("busy").classList.toggle("on",!!active);render();
    if(finished){fetchHistory();if(view==="setup")refresh();if(view!=="monitor")toast("任务已更新 · "+labels[run.status])}
  }finally{polling=false}
}
async function launch(action,id){
  $("start").disabled=true;
  try{const result=await api(action,action==="start"?collect():{id});active=current=result.id;show("monitor")}
  finally{refresh()}
}
async function check(){
  try{const d=await api("check",collect());$("reportCheck").className="ok";$("reportCheck").textContent="本地配置检查通过 · "+d.total+" 页。"+d.notes.join("。");return true}
  catch(e){$("reportCheck").className="bad";$("reportCheck").textContent=e.message;return false}
  finally{$("reportCheck").hidden=false}
}
$("check").onclick=check;
$("start").onclick=async()=>{
  if(!await check())return;
  if(cfg.mode==="live"&&cfg.sections.some(k=>k!=="cpk")){
    $("confirmText").textContent=cfg.month+" · "+$("nPages").textContent+" 页\n"+cfg.sections.map(k=>names[k]).join(" / ")+"\n\n将向公司 Productivity Suite 发送所选页面的提示文档、证据 CSV"+(cfg.dictionary?"和数据字典":"")+"。请核对分级和快照。Tracker 仅在本机处理。";
    $("confirm").showModal()
  }else await launch("start")
};
$("send").onclick=()=>{$("confirm").close();launch("start")};
$("cancel").onclick=()=>$("confirm").close();
$("folder").onclick=()=>api("open");
$("mergeOnly").onclick=async()=>{const path=await api("browse",{type:"json"});if(path){toast("正在根据选定的合并配置生成报告");toast(await api("merge_existing",{path}))}};
$("resumeLast").onclick=()=>launch("resume",last.id);
$("selectAll").onclick=()=>{const on=cfg.sections.length!==4;cfg.order.forEach(k=>$("use_"+k).checked=on);if(on&&!pages.length)loadPages();refresh()};
$("filter").onchange=render;
$("query").oninput=()=>{for(const l of $("checks").children)l.hidden=!l.textContent.toLowerCase().includes($("query").value.toLowerCase())};
$("choosePages").onclick=()=>$("pageList").hidden=!$("pageList").hidden;
for(const b of ["allPages","noPages"])$(b).onclick=()=>{pages.forEach((p,i)=>$("pg_"+i).checked=b==="allPages");refresh()};
$("setup").addEventListener("change",e=>e.target.id==="mode"?switchMode():refresh());
document.addEventListener("click",async e=>{
  const b=e.target.closest("button"); if(!b)return;
  if(b.dataset.tab){if(b.dataset.tab==="monitor"&&active)current=active;show(b.dataset.tab);return}
  let {op,key,type}=b.dataset;
  if(!op)return;
  if(op==="browse"){const p=await api("browse",{type});if(p){$(key).value=p;refresh();if(key==="analysis")await loadPages()}}
  else if(op==="view"){current=key;show("monitor")}
  else if(op==="open")await api("open",{id:current,file:key});
  else if(op==="up"||op==="down"){
    const i=cfg.order.indexOf(key),j=i+(op==="up"?-1:1);
    if(j>=0&&j<4){[cfg.order[i],cfg.order[j]]=[cfg.order[j],cfg.order[i]];cfg.order.forEach(k=>$("sections").append($("sec_"+k)));refresh()}
  }else if(["pause","continue","stop"].includes(op)){await api(op,{id:current});await poll()}
  else if(["resume","retry","rebuild","combine"].includes(op))await launch(op,current);
});
async function init(){
  const data=await api("init");cfg=data.config;demo=data.demo;options=data.options;active=data.active;
  setHistory(data.history);current=active||data.last||hist[0]?.id;
  $("runtime").textContent=data.python;$("location").textContent="运行目录 · "+data.runs;
  build();await loadPages();
  if(active)show("monitor");
  setInterval(()=>{if(active||view==="monitor")poll()},1400)
}
init();
