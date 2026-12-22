"""Combine completed complaint-report HTML/PPTX pairs in a configured order.

The source workflows are not rerun. Existing HTML files are embedded in one
reader, while Microsoft PowerPoint copies the existing native slides into one
editable presentation. PowerPoint is automated directly from Python, with a
Windows Script Host fallback, so PowerShell Constrained Language Mode does not
block the merge. The combined HTML downloads that merged PPTX.
"""

from __future__ import annotations

import argparse
import base64
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_OUT_DIR = BASE_DIR / "product_channel_output"


def load_config(path: Path) -> Dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict) or data.get("schema_version") != 1:
        raise ValueError("Config must be a JSON object with schema_version = 1.")
    sources = data.get("sources")
    if not isinstance(sources, list) or not sources:
        raise ValueError("Config must contain a non-empty sources list.")
    for index, item in enumerate(sources, start=1):
        if not isinstance(item, dict) or not item.get("html") or not item.get("pptx"):
            raise ValueError(f"sources[{index}] must contain html and pptx paths.")
    return data


def resolve_path(value: str, config_dir: Path) -> Path:
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = config_dir / path
    return path.resolve()


def source_page_count(source_html: str) -> int:
    count = len(re.findall(r'<section\b[^>]*class=["\'][^"\']*\bpage\b', source_html, flags=re.I))
    return max(1, count)


def static_reader_html(source_html: str, report_token: str = "embedded-report") -> str:
    # Each report runs in its own iframe, so its original CSS remains isolated.
    # Scripts and local toolbar buttons are removed because the combined reader
    # owns the only PPTX download action.
    source_html = re.sub(r"<script\b[^>]*>.*?</script\s*>", "", source_html, flags=re.I | re.S)
    source_html = re.sub(
        r'<div\b[^>]*class=["\'][^"\']*(?:toolbar|download-bar)[^"\']*["\'][^>]*>.*?</div\s*>',
        "",
        source_html,
        flags=re.I | re.S,
    )
    isolation_css = """
<style>
html,body{margin:0!important;background:#fff!important;overflow:hidden!important}
.toolbar,.download-bar{display:none!important}
.page{box-shadow:none!important}
</style>
"""
    resize_script = f"""
<script>
(()=>{{
  const token={json.dumps(report_token)};
  let lastHeight=0;
  const reportHeight=()=>{{
    const height=Math.ceil(Math.max(
      document.documentElement ? document.documentElement.scrollHeight : 0,
      document.body ? document.body.scrollHeight : 0
    ));
    if(height>0 && height!==lastHeight){{
      lastHeight=height;
      parent.postMessage({{type:'complaint-report-height',token,height}},'*');
    }}
  }};
  window.addEventListener('load',()=>{{reportHeight();setTimeout(reportHeight,100);setTimeout(reportHeight,500)}});
  if(window.ResizeObserver){{new ResizeObserver(reportHeight).observe(document.documentElement)}}
}})();
</script>
"""
    if re.search(r"</head\s*>", source_html, flags=re.I):
        source_html = re.sub(r"</head\s*>", isolation_css + "</head>", source_html, count=1, flags=re.I)
    else:
        source_html = isolation_css + source_html
    if re.search(r"</body\s*>", source_html, flags=re.I):
        return re.sub(r"</body\s*>", resize_script + "</body>", source_html, count=1, flags=re.I)
    return source_html + resize_script


def _merge_pptx_with_python_com(source_pptx: List[Path], output_pptx: Path) -> None:
    """Merge through pywin32 without launching PowerShell."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is unavailable in the active Python environment") from exc

    app = target = None
    pythoncom.CoInitialize()
    try:
        try:
            app = win32com.client.DispatchEx("PowerPoint.Application")
        except Exception:
            # Some managed desktops block creation of an additional Office
            # server but permit automation of the user's existing instance.
            app = win32com.client.Dispatch("PowerPoint.Application")
        target = app.Presentations.Add()
        for source_path in source_pptx:
            # InsertFromFile preserves the original editable native slide objects.
            target.Slides.InsertFromFile(str(source_path), target.Slides.Count)
        if target.Slides.Count == 0:
            raise RuntimeError("No slides were copied from the source PPTX files.")
        target.SaveAs(str(output_pptx), 24)  # ppSaveAsOpenXMLPresentation
    finally:
        if target is not None:
            try:
                target.Close()
            except Exception:
                pass
        if app is not None:
            try:
                if app.Presentations.Count == 0:
                    app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _merge_pptx_with_vbscript(source_pptx: List[Path], output_pptx: Path) -> None:
    """Fallback that uses Windows Script Host rather than restricted PowerShell."""
    cscript = shutil.which("cscript.exe") or shutil.which("cscript")
    if not cscript:
        raise RuntimeError("Windows Script Host (cscript.exe) is unavailable")
    vb_script = r'''
Option Explicit
Dim fso, listFile, sourcePath, app, target, outputPath, failure
outputPath = WScript.Arguments(1)
Set fso = CreateObject("Scripting.FileSystemObject")
Set listFile = fso.OpenTextFile(WScript.Arguments(0), 1, False, -1)
On Error Resume Next
Set app = CreateObject("PowerPoint.Application")
If Err.Number <> 0 Then
  failure = "Cannot start PowerPoint: " & Err.Description
  WScript.Echo failure
  WScript.Quit 1
End If
Set target = app.Presentations.Add()
Do Until listFile.AtEndOfStream
  sourcePath = Trim(listFile.ReadLine)
  If Len(sourcePath) > 0 Then
    target.Slides.InsertFromFile sourcePath, target.Slides.Count
    If Err.Number <> 0 Then Exit Do
  End If
Loop
listFile.Close
If Err.Number = 0 And target.Slides.Count = 0 Then
  Err.Raise vbObjectError + 1, "combine_complaint_reports", "No slides were copied from the source PPTX files."
End If
If Err.Number = 0 Then target.SaveAs outputPath, 24
If Err.Number <> 0 Then failure = "PowerPoint merge failed: " & Err.Description
If Not target Is Nothing Then target.Close
If Not app Is Nothing Then
  If app.Presentations.Count = 0 Then app.Quit
End If
If Len(failure) > 0 Then
  WScript.Echo failure
  WScript.Quit 1
End If
'''
    with tempfile.TemporaryDirectory(prefix="complaint_report_merge_") as temp_dir:
        temp = Path(temp_dir)
        source_list_path = temp / "sources.txt"
        script_path = temp / "merge.vbs"
        # VBScript OpenTextFile format -1 reads UTF-16, preserving non-ASCII paths.
        source_list_path.write_text("\n".join(str(path) for path in source_pptx), encoding="utf-16")
        script_path.write_text(vb_script, encoding="utf-16")
        completed = subprocess.run(
            [cscript, "//NoLogo", str(script_path), str(source_list_path), str(output_pptx)],
            capture_output=True,
            text=True,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            timeout=300,
        )
        if completed.returncode:
            detail = (completed.stderr or completed.stdout or "Unknown Windows Script Host error").strip()
            raise RuntimeError(detail)


def merge_pptx_with_powerpoint(source_pptx: List[Path], output_pptx: Path) -> None:
    """Merge native slides while bypassing PowerShell Constrained Language Mode."""
    output_pptx.parent.mkdir(parents=True, exist_ok=True)
    output_pptx.unlink(missing_ok=True)
    errors = []
    try:
        print("Merging PPTX files through Python COM (PowerShell is not used).")
        _merge_pptx_with_python_com(source_pptx, output_pptx)
    except Exception as exc:
        errors.append(f"Python COM: {exc}")
        print(f"WARNING: Python COM merge was unavailable; trying Windows Script Host: {exc}")
        output_pptx.unlink(missing_ok=True)
        try:
            _merge_pptx_with_vbscript(source_pptx, output_pptx)
        except Exception as fallback_exc:
            errors.append(f"Windows Script Host: {fallback_exc}")
            output_pptx.unlink(missing_ok=True)
            install_command = f'"{sys.executable}" -m pip install pywin32'
            raise RuntimeError(
                "PowerPoint could not merge the presentations without PowerShell. "
                + " | ".join(errors)
                + "\nThe active virtual environment needs pywin32 because Windows Script Host "
                  "is unavailable or blocked. Install it with:\n"
                + install_command
            ) from fallback_exc
    if not output_pptx.exists() or output_pptx.stat().st_size == 0:
        raise RuntimeError(
            "PowerPoint automation completed without creating the combined PPTX. "
            + " | ".join(errors)
        )


def render_combined_html(
    *, title: str, source_html_paths: List[Path], combined_pptx: Path, output_html: Path
) -> None:
    embedded_reports = []
    for index, path in enumerate(source_html_paths, start=1):
        raw = path.read_text(encoding="utf-8-sig")
        page_count = source_page_count(raw)
        report_token = f"report-{index}"
        document = static_reader_html(raw, report_token)
        encoded = base64.b64encode(document.encode("utf-8")).decode("ascii")
        embedded_reports.append(
            f'<section class="source-report" aria-label="Report {index}: {html.escape(path.name)}">'
            f'<iframe title="Report {index}: {html.escape(path.name)}" '
            f'data-report-token="{report_token}" loading="eager" '
            f'style="height:{page_count * 1000 + 40}px" src="data:text/html;base64,{encoded}"></iframe>'
            "</section>"
        )
    pptx_b64 = base64.b64encode(combined_pptx.read_bytes()).decode("ascii")
    download_name = combined_pptx.name
    page = f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title>
<style>
*{{box-sizing:border-box}}html,body{{margin:0;background:#e9e9e9;font-family:Arial,Helvetica,sans-serif}}
.toolbar{{position:sticky;top:0;z-index:20;width:1640px;margin:auto;padding:10px 0;text-align:right;background:#e9e9e9}}
button{{border:0;border-radius:4px;background:#870000;color:#fff;font-weight:700;padding:9px 15px;cursor:pointer}}
.source-report{{width:1640px;margin:0 auto 24px}}
iframe{{display:block;width:1640px;border:0;background:#fff;overflow:hidden}}
@media(max-width:1640px){{.toolbar,.source-report,iframe{{width:100%}}}}
@media print{{.toolbar{{display:none}}body{{background:#fff}}.source-report{{margin:0}}}}
</style></head><body>
<div class="toolbar"><button id="pptx-download" type="button">Download as PPTX</button></div>
{''.join(embedded_reports)}
<script>
const reportFrames=new Map(Array.from(document.querySelectorAll('iframe[data-report-token]')).map(frame=>[frame.dataset.reportToken,frame]));
window.addEventListener('message',event=>{{
  const data=event.data;
  if(!data||data.type!=='complaint-report-height'||typeof data.token!=='string')return;
  const frame=reportFrames.get(data.token);const height=Number(data.height);
  if(!frame||!Number.isFinite(height)||height<100||height>100000)return;
  frame.style.height=`${{Math.ceil(height+8)}}px`;
}});
const pptxBase64={json.dumps(pptx_b64)};
document.getElementById('pptx-download').addEventListener('click',()=>{{
  const binary=atob(pptxBase64);const bytes=new Uint8Array(binary.length);
  for(let i=0;i<binary.length;i++)bytes[i]=binary.charCodeAt(i);
  const blob=new Blob([bytes],{{type:'application/vnd.openxmlformats-officedocument.presentationml.presentation'}});
  const url=URL.createObjectURL(blob);const link=document.createElement('a');link.href=url;
  link.download={json.dumps(download_name)};document.body.appendChild(link);link.click();link.remove();
  setTimeout(()=>URL.revokeObjectURL(url),1000);
}});
</script></body></html>'''
    output_html.parent.mkdir(parents=True, exist_ok=True)
    output_html.write_text(page, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Combine completed complaint HTML/PPTX reports in order.")
    parser.add_argument("--config", required=True, help="Ordered HTML/PPTX pairing JSON.")
    parser.add_argument("--out-dir", default=str(DEFAULT_OUT_DIR))
    parser.add_argument("--overwrite", action="store_true")
    args = parser.parse_args()

    config_path = Path(args.config).resolve()
    config = load_config(config_path)
    config_dir = config_path.parent
    html_paths = [resolve_path(item["html"], config_dir) for item in config["sources"]]
    pptx_paths = [resolve_path(item["pptx"], config_dir) for item in config["sources"]]
    missing = [str(path) for path in html_paths + pptx_paths if not path.is_file()]
    if missing:
        raise FileNotFoundError("Missing configured source files:\n- " + "\n- ".join(missing))

    output_stem = str(config.get("output_stem") or "combined_complaint_report").strip()
    if not re.fullmatch(r"[A-Za-z0-9_.-]+", output_stem):
        raise ValueError("output_stem may contain only letters, numbers, underscore, dot and hyphen.")
    out_dir = Path(args.out_dir).resolve()
    output_pptx = out_dir / f"{output_stem}.pptx"
    output_html = out_dir / f"{output_stem}.html"
    existing = [path for path in (output_html, output_pptx) if path.exists()]
    if existing and not args.overwrite:
        raise FileExistsError("Output already exists; use --overwrite to replace it: " + ", ".join(map(str, existing)))
    for path in existing:
        path.unlink()

    merge_pptx_with_powerpoint(pptx_paths, output_pptx)
    render_combined_html(
        title=str(config.get("title") or "Combined Complaint Report"),
        source_html_paths=html_paths,
        combined_pptx=output_pptx,
        output_html=output_html,
    )
    print(f"Combined HTML: {output_html}")
    print(f"Editable combined PPTX: {output_pptx}")
    print(f"Source reports: {len(html_paths)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
