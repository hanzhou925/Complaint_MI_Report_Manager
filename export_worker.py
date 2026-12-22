"""One isolated headless export per process, using the report's native download."""
from pathlib import Path
import sys
from settings import analysis, cpk

if __name__=="__main__":
    _,key,html,ppt,channel=sys.argv
    exporter=analysis if key=="analysis" else cpk
    exporter.export_pptx_from_html(Path(html),Path(ppt),channel)
