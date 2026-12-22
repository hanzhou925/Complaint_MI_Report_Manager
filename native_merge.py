"""Lossless package join for matching PptxGenJS exports from this report family.

Keep the slide, chart and embedded workbook bytes untouched. For other decks the
manager delegates to the existing PowerPoint combiner in a bounded subprocess.
"""
import os
import posixpath
import re
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from settings import WF

P="http://schemas.openxmlformats.org/presentationml/2006/main"
R="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A="http://schemas.openxmlformats.org/drawingml/2006/main"
V="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
REL="http://schemas.openxmlformats.org/package/2006/relationships"
CT="http://schemas.openxmlformats.org/package/2006/content-types"
for name,ns in (("p",P),("r",R),("a",A),("vt",V)):
    ET.register_namespace(name,ns)
PRES="ppt/presentation.xml"
RELS="ppt/_rels/presentation.xml.rels"
TYPES="[Content_Types].xml"
APP="docProps/app.xml"
CORE="docProps/core.xml"
META={PRES,RELS,TYPES,APP,CORE}

class OtherTemplate(ValueError):
    pass

def expect(ok):
    if not ok:
        raise OtherTemplate("Unsupported or differing report templates")

def xml(node):
    return ET.tostring(node,encoding="utf-8",xml_declaration=True)

def check_links(parts):
    for path,blob in parts.items():
        if not path.endswith(".rels"):
            continue
        folder=posixpath.dirname(posixpath.dirname(path))
        for rel in ET.fromstring(blob):
            expect(rel.get("TargetMode")!="External")
            dst=posixpath.normpath(posixpath.join(folder,rel.get("Target"))).lstrip("/")
            expect(dst in parts)

def direct(paths,dest):
    parts={}
    index=0
    fixed=None
    for source in paths:
        with zipfile.ZipFile(source) as z:
            originals={n:z.read(n) for n in z.namelist() if not n.endswith("/")}
        expect(META<=set(originals) and b"PptxGenJS" in originals[APP])
        common={n:v for n,v in originals.items() if n not in META and not n.startswith(
            ("ppt/slides/","ppt/notesSlides/","ppt/charts/","ppt/embeddings/"))}
        document=ET.fromstring(originals[PRES])
        ids=document.find("{%s}sldIdLst"%P)
        expect(ids is not None and len(ids))
        rels=ET.fromstring(originals[RELS])
        mapping={e.get("Id"):e.get("Target") for e in rels if e.get("Type")==R+"/slide"}
        expect(len(mapping)==len(ids))
        overrides=ET.fromstring(originals[TYPES])
        for rel in list(rels):
            if rel.get("Id") in mapping:
                rels.remove(rel)
        size=document.find("{%s}sldSz"%P)
        expect(size is not None)
        if fixed is None:
            fixed=common
            dims=size.attrib
            parts.update(common)
            parts[CORE]=originals[CORE]
            pres=document
            slide_list=ids
            relationships=rels
            types=overrides
            app=ET.fromstring(originals[APP])
            for entry in list(types):
                if entry.get("PartName","").startswith(("/ppt/slides/","/ppt/notesSlides/","/ppt/charts/","/ppt/embeddings/")):
                    types.remove(entry)
        else:
            expect(fixed==common and dims==size.attrib)
        # The report family uses at most one chart-bearing source. Reject name collisions.
        for n,v in originals.items():
            if n.startswith(("ppt/charts/","ppt/embeddings/")):
                expect(n not in parts)
                parts[n]=v
        for el in ET.fromstring(originals[TYPES]):
            if el.get("PartName","").startswith(("/ppt/charts/","/ppt/embeddings/")):
                types.append(el)
        ordered=[mapping[x.attrib["{%s}id"%R]] for x in ids]
        if ids is slide_list:
            slide_list.clear()
        expect(len([n for n in originals if re.fullmatch(r"ppt/slides/slide\d+\.xml",n)])==len(ordered))
        for target in ordered:
            m=re.fullmatch(r"slides/slide(\d+)\.xml",target)
            expect(m)
            number=m[1]
            index+=1
            rid="rIdMI"+str(index)
            ET.SubElement(slide_list,"{%s}sldId"%P,{"id":str(255+index),"{%s}id"%R:rid})
            ET.SubElement(relationships,"{%s}Relationship"%REL,Id=rid,Type=R+"/slide",Target=f"slides/slide{index}.xml")
            for folder,stem,kind in (("slides","slide","slide"),("notesSlides","notesSlide","notesSlide")):
                old=f"{stem}{number}.xml"
                new=f"{stem}{index}.xml"
                path=f"ppt/{folder}/{new}"
                parts[path]=originals[f"ppt/{folder}/{old}"]
                changes=ET.fromstring(originals[f"ppt/{folder}/_rels/{old}.rels"])
                for rel in changes:
                    role=rel.get("Type").split("/")[-1]
                    if role in ("slide","notesSlide"):
                        expect(rel.get("Target").endswith(f"/{role}{number}.xml"))
                        rel.set("Target",f"../{role}s/{role}{index}.xml")
                    else:
                        expect(role in ("chart","notesMaster","slideLayout"))
                parts[f"ppt/{folder}/_rels/{new}.rels"]=xml(changes)
                ET.SubElement(types,"{%s}Override"%CT,PartName="/"+path,
                    ContentType="application/vnd.openxmlformats-officedocument.presentationml."+kind+"+xml")
    expect(index>0)
    for tag in ("Slides","Notes"):
        app.find("{*}"+tag).text=str(index)
    app.find("{*}HeadingPairs")[0][-1][0].text=str(index)
    titles=app.find("{*}TitlesOfParts")[0]
    for el in list(titles)[3:]:
        titles.remove(el)
    titles.set("size",str(3+index))
    for i in range(index):
        ET.SubElement(titles,"{%s}lpstr"%V).text=f"Slide {i+1}"
    parts.update({PRES:xml(pres),RELS:xml(relationships),TYPES:xml(types),APP:xml(app)})
    check_links(parts)
    tmp=dest.with_suffix(".partial")
    with zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED) as out:
        for n,v in parts.items():
            out.writestr(n,v)
    tmp.replace(dest)

def join(paths,dest):
    try:
        direct(paths,dest)
        return "Native · matching report templates"
    except (OtherTemplate,KeyError,AttributeError,IndexError,ET.ParseError):
        # Keep the original Office implementation available without blocking the manager.
        cmd=[sys.executable,"-B","-c",
             "from pathlib import Path;import sys,combine_complaint_reports as c;"
             "c.merge_pptx_with_powerpoint([Path(p) for p in sys.argv[2:]],Path(sys.argv[1]))",
             str(dest),*[str(p) for p in paths]]
        try:
            proc=subprocess.run(cmd,cwd=WF,capture_output=True,text=True,encoding="utf-8",errors="replace",
                                env={**os.environ,"PYTHONUTF8":"1"},timeout=180)
        except subprocess.TimeoutExpired as exc:
            raise ValueError("PowerPoint 合并超过 180 秒，独立报告均保留。请检查桌面弹窗后仅重试合并") from exc
        if proc.returncode:
            raise ValueError("PowerPoint 合并失败 · "+proc.stderr[-480:])
        return "PowerPoint"
