"""Verify short actual quotations and constrain numeric additions to a single source span."""
import hashlib
import json
from pathlib import Path
import re
import unicodedata

SPACE=re.compile(r"\s+")
RATIO=r"(?:%|‰|°[CF]|[kMGT]?Pa|[kMGT]?Hz|[knumµμ]?(?:mol|[sgmLlAWFVJ])|[mµμ]M|ng|kg|ms|ns|µs|μs|km|cm|mm|nm|µm|μm|h|Å|dB)(?:(?:[ \t]*(?:/|[·⋅×*])[ \t]*[A-Za-zµμ°Å]+(?:\^?[+-]?\d+)?)|(?:[ \t]+[A-Za-zµμ°Å]+\^?[+-]\d+))*(?![A-Za-zµμ])"
NUM=re.compile(r"(?<![\w.])([-+]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)(?:[eE][-+]?\d+)?)(?:[ \t]*("+RATIO+r"))?(?![\w]|\.\d)")
ID=re.compile(r"[A-Za-z][A-Za-z0-9_-]{0,63}\Z")

def normalize(x):
    return SPACE.sub(" ",unicodedata.normalize("NFKC",x).replace("−","-")).strip()


def resolve(root,rel):
    if not isinstance(rel,str) or not rel or chr(92) in rel:
        raise ValueError("input file must be a forward-slash path within the case")
    p=(root/rel).resolve()
    if not p.is_relative_to(root):
        raise ValueError("input path escapes the case directory")
    return p


def numbers(s):
    return {(n.replace(",","").lower(),SPACE.sub("",u)) for n,u in NUM.findall(normalize(s))}


def _matches(text,quote):
    if not quote:
        return []
    out=[]
    for m in re.finditer(re.escape(quote),text):
        i,j=m.span()
        l,r=text[i-1:i] if i else "",text[j:j+1]
        if l and l.isascii() and l.isalnum() and quote[0].isascii() and quote[0].isalnum():
            continue
        if r and r.isascii() and r.isalnum() and quote[-1].isascii() and quote[-1].isalnum():
            continue
        if (quote[0].isdigit() and l in {"+","-",".",","}) or (quote.startswith(".") and l.isdigit()):
            continue
        if numbers(quote) and (r in {"%","‰"} or r in {".",","} and text[j+1:j+2].isdigit()
                          or re.match(r"\s*(?:[/·⋅]\s*[A-Za-zµμ]|[A-Za-zµμ]+\^?-\d)",text[j:])):
            continue
        out.append([i,j])
        if len(out)>8:
            break
    return out


def audit_refs(root,refs,asset_dir):
    """UTF-8 text or physical one-based PDF pages. Crop native visual evidence, not guessed data."""
    if not isinstance(refs,list) or len(refs)>250:
        raise ValueError("declare a list of at most 250 evidence references")
    import pymupdf
    from contextlib import ExitStack
    checked={}; issues=[]
    files={}
    asset_dir.mkdir(exist_ok=True)
    with ExitStack() as stack:
        for v in refs:
            if not isinstance(v,dict) or not isinstance(v.get("id"),str) or not ID.fullmatch(v["id"]):
                raise ValueError("every evidence ID must be a safe unique slug")
            k=v["id"]
            if k.casefold() in {x.casefold() for x in checked}:
                raise ValueError("duplicate evidence ID")
            path=resolve(root,v.get("file"))
            item={"file":v["file"],"page":v.get("page"),"verified":False,"quote":v.get("quote","")}
            checked[k]=item
            try:
                if not path.is_file():
                    raise FileNotFoundError("actual cited input missing")
                if path not in files:
                    if path.stat().st_size>128*(1<<20):
                        raise ValueError("evidence source too large for in-memory verification")
                    data=path.read_bytes()
                    h=hashlib.sha256(data).hexdigest()
                    if path.suffix.lower()==".pdf":
                        doc=stack.enter_context(pymupdf.open(stream=data,filetype="pdf"))
                        if doc.needs_pass:
                            raise ValueError("locked PDF, actual evidence unavailable")
                        files[path]=(h,doc)
                    elif path.suffix.lower() in (".txt",".md",".json",".csv",".tsv"):
                        files[path]=(h,data.decode("utf-8-sig"))
                    else:
                        raise ValueError("only actual PDF and UTF-8 text evidence are supported")
                item["source_sha256"],d=files[path]
                if isinstance(d,str):
                    if v.get("page") not in (None,1) or v.get("bbox") is not None:
                        raise ValueError("text inputs do not have PDF page coordinates")
                    text=d
                    item["location"]="source text"
                else:
                    n=v.get("page")
                    if type(n) is not int or not 1<=n<=len(d):
                        raise ValueError("page must be a physical one-based PDF page")
                    page=d[n-1]
                    item["location"]=f"Physical PDF page {n}"
                    box=None
                    b=v.get("bbox")
                    if b is not None:
                        if not isinstance(b,list) or len(b)!=4 or not all(type(j) in (int,float) for j in b):
                            raise ValueError("bbox takes four unrotated PDF point coordinates")
                        box=pymupdf.Rect(b)
                        if box.is_empty or not (page.rect*page.derotation_matrix).contains(box) or box.get_area()>3_000_000:
                            raise ValueError("crop not within actual PDF page or too large")
                        asset=asset_dir/f"{k}.png"
                        page.get_pixmap(clip=box*page.rotation_matrix,matrix=pymupdf.Matrix(2,2),alpha=False).save(asset)
                        item["asset"]={"file":asset.name,"bbox":b,"sha256":hashlib.sha256(asset.read_bytes()).hexdigest()}
                    text=page.get_text(clip=box)
                quote=normalize(v.get("quote",""))
                flat=normalize(text)
                locations=_matches(flat,quote)
                if len(locations)==1:
                    lo,hi=locations[0]
                    item.update(verified=True,actual_text=flat[lo:hi],status="verified")
                elif not quote and item.get("asset"):
                    item["status"]="verified_crop_only"
                else:
                    item["status"]="ambiguous_quote" if locations else ("ocr_needed" if not flat else "quote_not_found")
                    issues.append({"evidence":k,"reason":item["status"]})
            except (ValueError, RuntimeError, OSError, TypeError, OverflowError) as e:
                item["status"]="unverified"
                issues.append({"evidence":k,"reason":str(e)})
    return checked,issues


def validate_claim(text,keys,refs,old=""):
    """Existing numbers may stay unchanged in a literal edit; new numeric facts need one quote."""
    if not isinstance(keys,list) or not all(isinstance(x,str) for x in keys):
        raise ValueError("claim evidence must be a list of reference IDs")
    sources=[refs[k] for k in keys if k in refs and refs[k]["verified"]]
    if not keys or len(sources)!=len(keys):
        return "A textual claim requires verified evidence IDs"
    found=numbers(text)
    if found and not any(found<=numbers(v["actual_text"]) for v in sources):
        return "New numerical claims require quantity and unit together in one verified quotation"
    return None
