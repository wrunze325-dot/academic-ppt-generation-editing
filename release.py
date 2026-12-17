"""Render native PPTX and publish one checked revision without touching prior outputs."""
import hashlib
from pathlib import Path
import os
import shutil
import subprocess
import tempfile


def file_hash(p):
    h=hashlib.sha256()
    with Path(p).open("rb") as f:
        while block:=f.read(1<<20):
            h.update(block)
    return h.hexdigest()


def render_pptx(path,out,tag="presentation"):
    """Export real slides through installed LibreOffice; thumbnails are actual PDF pixels."""
    import pymupdf
    if os.getenv("ACADEMIC_PPT_NO_RENDER")=="1":
        raise RuntimeError("real Office rendering unavailable (disabled for this run)")
    renderer=os.getenv("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
    if not renderer:
        raise RuntimeError("no real LibreOffice renderer on PATH; use the provided Office renderer")
    path,out=Path(path).resolve(),Path(out).resolve()
    out.mkdir(parents=True,exist_ok=True)
    pdf=out/(tag+".pdf")
    with tempfile.TemporaryDirectory(prefix="academic-slides-render-") as td:
        temp=Path(td)
        proc=subprocess.run([renderer,"-env:UserInstallation="+(temp/"profile").as_uri(),"--headless",
                             "--convert-to","pdf","--outdir",str(temp),str(path)],
                            capture_output=True,text=True,timeout=150)
        rendered=temp/(path.stem+".pdf")
        if proc.returncode or not rendered.is_file():
            raise RuntimeError(f"Office renderer exited {proc.returncode}: {(proc.stderr or proc.stdout)[-600:]}")
        shutil.copyfile(rendered,pdf)
    preview=out/(tag+"-preview")
    preview.mkdir()
    pages=[]
    with pymupdf.open(pdf) as d:
        for i,p in enumerate(d,1):
            if p.rect.width <=0 or p.rect.height<=0 or p.rect.width*p.rect.height>10_000_000:
                raise ValueError("invalid or excessive PDF canvas")
            pix=p.get_pixmap(matrix=pymupdf.Matrix(1.3,1.3),alpha=False)
            png=preview/f"slide-{i:03}.png"
            pix.save(png)
            data=p.get_text("dict")
            spans=[s for b in data.get("blocks",[]) if b.get("type")==0
                     for l in b.get("lines",[]) for s in l.get("spans",[])]
            frames=[s["bbox"] for s in spans if s["text"].strip()]
            issues=[]
            if any(x[0]<-0.8 or x[1]<-0.8 or x[2]>p.rect.width+0.8 or x[3]>p.rect.height+0.8 for x in frames):
                issues.append("Text bounds outside rendered canvas")
            txt=p.get_text()
            if "\ufffd" in txt:
                issues.append("Replacement glyph found in actual PDF text")
            pages.append({"page":i,"bounds_pt":[p.rect.width,p.rect.height],"text":txt,
                          "fonts":sorted(set(s["font"] for s in spans)),"issues":issues,
                          "image":png.relative_to(out).as_posix(),
                          "pixels_sha256":hashlib.sha256(pix.samples).hexdigest()})
    if not pages:
        raise RuntimeError("renderer returned an empty PDF")
    return {"backend":"LibreOffice","pdf":pdf.name,"sha256":file_hash(pdf),"pages":pages}


def compare_pages(parent, revision, targets):
    changes=[]
    if len(parent["pages"])!=len(revision["pages"]):
        raise ValueError("actual rendered page count changed during a targeted edit")
    for old,new in zip(parent["pages"],revision["pages"]):
        n=old["page"]
        same=old["pixels_sha256"]==new["pixels_sha256"]
        changes.append({"slide":n,"authorized":n in targets,"pixels_unchanged":same,
                        "prior_sha256":old["pixels_sha256"],"current_sha256":new["pixels_sha256"],
                        "text_unchanged":old["text"]==new["text"]})
    return changes


def publish_revision(stage,destination):
    """New folders only. result.json is the commit marker, installed last."""
    stage,destination=Path(stage).resolve(),Path(destination).resolve()
    expected=stage/"result.json"
    if not expected.is_file():
        raise ValueError("no complete result record to publish")
    initial=sorted(stage.iterdir(),key=lambda p:(p.name=="result.json",p.name))
    if destination.exists() and (not destination.is_dir() or any(destination.iterdir())):
        raise ValueError("destination is nonempty; choose a new revision, previous files were not touched")
    destination.mkdir(parents=True,exist_ok=True)
    # The target can be a mounted output directory. Stage a verified copy on
    # its filesystem before moving entries into place, and roll back only our own files.
    with tempfile.TemporaryDirectory(prefix=".verified-",dir=destination) as td:
        temp=Path(td)
        for item in initial:
            if item.is_dir():
                shutil.copytree(item,temp/item.name)
            else:
                shutil.copy2(item,temp/item.name)
        before={p.relative_to(stage).as_posix():file_hash(p) for p in stage.rglob("*") if p.is_file()}
        after={p.relative_to(temp).as_posix():file_hash(p) for p in temp.rglob("*") if p.is_file()}
        if before!=after:
            raise IOError("copy verification failed")
        moved=[]
        try:
            for item in initial:
                final=destination/item.name
                if final.exists() or final.is_symlink():
                    raise RuntimeError("conflicting concurrent output revision")
                (temp/item.name).rename(final)
                moved.append(final)
        except BaseException:
            for path in reversed(moved):
                if path.is_dir():
                    shutil.rmtree(path)
                elif path.is_file():
                    path.unlink()
            raise
