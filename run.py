"""Case-directed native presentation build with auditable publication."""
from pathlib import Path
import argparse
import json
import os
import tempfile
import zipfile

from release import file_hash, render_pptx, compare_pages, publish_revision
from witness import resolve, audit_refs, validate_claim, normalize

CASE_FILES=("case.json","material.json","artifacts/slide-workorder.json")
BASE_FIELDS=("case_id","status","editable_source","export_artifact","content_map","compliance_checks","exceptions")


def read(p):
    with Path(p).open(encoding="utf-8-sig") as f:
        d=json.load(f)
    if not isinstance(d,dict):
        raise ValueError(f"{Path(p).name} is not a JSON object")
    return d


def dump(p,d):
    p.write_text(json.dumps(d,indent=2,ensure_ascii=False,allow_nan=False)+"\n",encoding="utf-8")


def pick(objs,keys):
    for o in objs:
        if not isinstance(o,dict):
            continue
        for d in (o,o.get("constraints",{}),o.get("presentation",{}),o.get("files",{})):
            if isinstance(d,dict):
                for k in keys:
                    if k in d and d[k] is not None:
                        return d[k]


def mode(v):
    return {"gen":"generate","new":"generate","template":"generate","create":"generate",
            "generate":"generate","edit":"edit","adapt":"adapt","modify":"edit"}.get(
            str(v).strip().lower())


def pathfield(root,plan,ws,key,aliases,defaults,required):
    declared=pick(ws,aliases)
    if isinstance(declared,dict):
        declared=declared.get("path",declared.get("file"))
    provided=plan.get(key)
    if isinstance(declared,str) and provided is not None and resolve(root,provided)!=resolve(root,declared):
        raise ValueError(f"plan cannot replace real {key} specified by the workorder")
    candidate=declared if isinstance(declared,str) else provided
    if candidate is None:
        candidate=next((v for v in defaults if (root/v).is_file()),None)
    if candidate is None:
        if required:
            raise FileNotFoundError(f"actual {key} is missing")
        return None
    p=resolve(root,candidate)
    if not p.is_file():
        raise FileNotFoundError(f"actual {key} is missing: {candidate}")
    if p.suffix.lower() not in (".pptx",".potx"):
        raise ValueError(f"expected actual native Office file for {key}")
    return p


def contract(case):
    c=case.get("output_contract")
    if isinstance(c,list):
        return {v for v in c if isinstance(v,str)},None
    if isinstance(c,dict):
        s=c.get("schema",c)
        if isinstance(s,dict) and isinstance(s.get("properties"),dict):
            return set(s.get("required",[])),s
        for k in ("required","required_fields","fields"):
            if isinstance(c.get(k),dict):
                return set(c[k]),None
            if isinstance(c.get(k),list):
                return {i if isinstance(i,str) else i.get("name",i.get("field"))
                        for i in c[k] if isinstance(i,(str,dict))}-{None},None
    return set(),None


def bind(value,ctx,stage):
    if isinstance(value,list):
        return [bind(v,ctx,stage) for v in value]
    if not isinstance(value,dict):
        return value
    if set(value)=={"$file"}:
        p=resolve(stage,value["$file"])
        if not p.is_file():
            raise FileNotFoundError(f"missing output artifact: {value['$file']}")
        return p.relative_to(stage).as_posix()
    if set(value)=={"$from"}:
        x=ctx
        for k in value["$from"].split("/"):
            x=x[int(k)] if isinstance(x,list) else x[k]
        return x
    return {k:bind(v,ctx,stage) for k,v in value.items()}


def json_schema_errors(obj,s):
    if s is None:
        return []
    def nonlocal_ref(x):
        if isinstance(x,list):
            return any(map(nonlocal_ref,x))
        if isinstance(x,dict):
            return any((k in {"$ref","$dynamicRef","$recursiveRef"} and
                        isinstance(v,str) and not v.startswith("#")) or nonlocal_ref(v) for k,v in x.items())
        return False
    if nonlocal_ref(s):
        return ["Nonlocal schema reference not retrieved"]
    try:
        import jsonschema
        cls=jsonschema.validators.validator_for(s)
        cls.check_schema(s)
        return [f"{list(e.path)}: {e.message}" for e in cls(s).iter_errors(obj)]
    except Exception as e:
        return [f"Schema could not be validated: {type(e).__name__}: {e}"]


def final_result(case,plan,ctx,stage,status):
    required,s=contract(case)
    cid=case.get("case_id",case.get("id"))
    actual={"case_id":cid,"status":status,
            "editable_source":"presentation.pptx" if (stage/"presentation.pptx").is_file() else None,
            "export_artifact":"presentation.pdf" if (stage/"presentation.pdf").is_file() else None,
            "content_map":ctx["content_map"],"compliance_checks":ctx["checks"],"exceptions":ctx["issues"]}
    if s and s.get("additionalProperties") is False:
        actual={k:v for k,v in actual.items() if k in set(s["properties"])|required|{"case_id"}}
    bindings=plan.get("result_fields",{})
    mapping=plan.get("status_values",{})
    for key,definition in (bindings.items() if isinstance(bindings,dict) else ()):
        if key in {"case_id","status","exceptions","editable_source","export_artifact"} or (
            s and s.get("additionalProperties") is False and key not in s["properties"]):
            continue
        try:
            actual[key]=bind(definition,ctx,stage)
        except (OSError,ValueError,TypeError,KeyError,IndexError,AttributeError) as e:
            ctx["issues"].append(f"Result field {key}: {e}")
    for key in required-actual.keys():
        actual[key]=None
        ctx["issues"].append(f"Required contract field {key} could not be resolved")
    if not cid:
        ctx["issues"].append("No trusted case identifier in actual case.json")
    if not case.get("output_contract"):
        ctx["issues"].append("Actual case did not expose its output contract")
    if status=="ok" and ctx["issues"]:
        status="partial"
    if "status" in actual:
        actual["status"]=mapping.get(status,status) if isinstance(mapping,dict) else status
    errors=json_schema_errors(actual,s)
    if errors:
        ctx["issues"].extend(errors)
        if status=="ok":
            status="partial"
            if "status" in actual:
                actual["status"]=mapping.get(status,status) if isinstance(mapping,dict) else status
    return actual,status


def scan(root):
    docs, missing, invalid={},[],{}
    for k in CASE_FILES:
        f=root/k
        if not f.is_file():
            missing.append(k)
            continue
        try:
            if not f.resolve().is_relative_to(root):
                raise ValueError("input escapes case directory")
            if k=="material.json":
                d=json.loads(f.read_text(encoding="utf-8-sig"))
                if not isinstance(d,(list,dict)):
                    raise ValueError("material manifest must be an object or a list")
                docs[k]=d
            else:
                docs[k]=read(f)
        except (ValueError,OSError) as err:
            invalid[k]=str(err)
    fs=[f.relative_to(root).as_posix() for f in sorted(root.rglob("*")) if f.is_file()
        and f.resolve().is_relative_to(root)]
    return {"documents":docs,"missing":missing,"invalid":invalid,"material_paths":fs[:250]}


def pptx_styles(path):
    with zipfile.ZipFile(path) as f:
        return {file_hash_bytes(f.read(k)) for k in f.namelist()
                if k.startswith(("ppt/slideMasters/","ppt/theme/","ppt/slideLayouts/")) and k.endswith(".xml")}


def file_hash_bytes(data):
    import hashlib
    return hashlib.sha256(data).hexdigest()


def sanitize_inputs(plan,witnesses,mode_,stage):
    from witness import validate_claim
    if mode_ in ("edit","adapt"):
        edits=plan.get("edits")
        if not isinstance(edits,list) or not edits:
            raise ValueError("targeted edit requires actual slide/shape operations")
        for e in edits:
            err=validate_claim(e["text"],e.get("evidence",[]),witnesses,old=e["expected"])
            if err:
                raise ValueError(f"slide {e.get('slide')}: {err}")
        return edits
    slides=plan.get("slides")
    if not isinstance(slides,list) or not slides or len(slides)>75:
        raise ValueError("plan requires 1–75 slide objects")
    safe=[]
    for i,row in enumerate(slides,1):
        refs=row.get("evidence",[])
        for value in (row["title"],*row.get("bullets",[])):
            if not isinstance(value,str):
                raise ValueError("titles and bullets must be editable string content")
            err=validate_claim(value,refs,witnesses)
            if err:
                raise ValueError(f"slide {i}: {err}")
        if not isinstance(row.get("notes"),str) or not row["notes"].strip():
            raise ValueError(f"slide {i}: do not omit speaker notes")
        err=validate_claim(row["notes"],refs,witnesses)
        if err:
            raise ValueError(f"slide {i} notes: {err}")
        pictures=[]
        for eid in row.get("pictures",[]):
            src=witnesses.get(eid)
            if not src or "asset" not in src or src["status"] not in ("verified","verified_crop_only"):
                raise ValueError(f"slide {i}: picture {eid} is not a verified actual source crop")
            x=src["asset"]
            pictures.append({"path":str(stage/"assets"/x["file"]),"caption":src["location"]})
        native=dict(row,pictures=pictures)
        safe.append(native)
    return safe


def build(root,plan_file,out):
    from release import render_pptx,compare_pages
    from witness import audit_refs
    root,out=Path(root).resolve(),Path(out).resolve()
    if out==root or out.is_relative_to(root):
        raise ValueError("output must not be inside the original inputs")
    if out.exists() and (not out.is_dir() or any(out.iterdir())):
        raise ValueError("use a new or empty output directory; the prior revision was not changed")
    contents=scan(root)
    docs=contents["documents"]
    case=docs.get("case.json",{})
    order=docs.get("artifacts/slide-workorder.json",{})
    material=docs.get("material.json",{})
    ws=(order,case,material)
    ctx={"content_map":[],"checks":[],"issues":[],"sources":{},"changes":[]}
    status="failed"
    plan={}
    with tempfile.TemporaryDirectory(prefix="academic-edit-stage-") as td:
        stage=Path(td)
        try:
            if contents["missing"]:
                raise FileNotFoundError("missing official inputs: "+", ".join(contents["missing"]))
            if contents["invalid"]:
                raise ValueError(f"invalid official input JSON: {contents['invalid']}")
            plan=read(plan_file)
            exact=mode(pick(ws,("mode","presentation_mode","operation","task_mode")))
            ask=mode(plan.get("mode"))
            if not ask or exact and ask!=exact:
                raise ValueError("plan must select the exact workorder mode")
            stage_plan=dict(plan,mode=ask)
            dump(stage/"plan.json",stage_plan)
            for name in CASE_FILES:
                ctx["sources"][name]={"sha256":file_hash(root/name)}
            count=pick(ws,("total_slide_count","slide_count","required_slide_count","target_slide_count"))
            limit=pick(ws,("max_slides","slide_limit"))
            if count is not None and (type(count) is not int or not 1<=count<=75):
                raise ValueError("invalid workorder exact slide count")
            if limit is not None and (type(limit) is not int or not 1<=limit<=75):
                raise ValueError("invalid workorder max slide limit")
            audience=pick(ws,("audience","target_audience"))
            seconds=pick(ws,("duration_seconds","talk_seconds","total_seconds"))
            minutes=pick(ws,("duration_minutes","talk_minutes","presentation_minutes"))
            if seconds is None and type(minutes) in (float,int):
                seconds=60*minutes
            ctx["audience_and_time"]={"audience":audience,"limit_seconds":seconds,
                                      "requested_total":count,"max_slides":limit,"pages":[]}
            if audience is not None and plan.get("audience",audience)!=audience:
                raise ValueError("plan changes the actual intended audience")
            if seconds is not None and plan.get("duration_seconds",seconds)!=seconds:
                raise ValueError("plan changes the actual workorder duration")
            if pick(ws,("source_preservation", "preserve_source")) is False:
                ctx["checks"].append("Even when not required, initial sources are never overwritten")
            actual_template=pathfield(root,plan,ws,"template",("target_template","template","template_path"),
                                      ("artifacts/target-template.pptx","target-template.pptx"),ask in ("generate","adapt"))
            parent=pathfield(root,plan,ws,"starting_deck",("starting_deck","deck","starting_deck_path"),
                              ("artifacts/starting-deck.pptx","starting-deck.pptx"),ask!="generate")
            for f in (actual_template,parent):
                if f:
                    ctx["sources"][f.relative_to(root).as_posix()]={"sha256":file_hash(f)}
            if ask in ("edit","adapt") and actual_template and not pptx_styles(actual_template)<=pptx_styles(parent):
                raise ValueError("automatic safe adaptation across mismatched native styles is unsupported; no generic restyling used")
            witnesses,issues=audit_refs(root,plan.get("evidence",[]),stage/"assets")
            ctx["issues"].extend(issues)
            dump(stage/"claim-source.json",witnesses)
            operations=sanitize_inputs(plan,witnesses,ask,stage)
            if ask=="generate":
                if count is not None and len(operations)!=count or limit is not None and len(operations)>limit:
                    raise ValueError("planned slides do not meet workorder's total count")
                for i,s in enumerate(operations,1):
                    t=s.get("seconds")
                    if t is not None and (type(t) not in (int,float) or not 0<t<7200):
                        raise ValueError(f"invalid time on slide {i}")
                    ctx["audience_and_time"]["pages"].append({"slide":i,"seconds":t})
                times=[p["seconds"] for p in ctx["audience_and_time"]["pages"]]
                if seconds is not None and (any(t is None for t in times) or sum(times)>seconds):
                    raise ValueError("actual time budget requires an explicit per-slide plan within the budget")
                from new_deck import generate
                report=generate(actual_template,operations,stage/"presentation.pptx")
                for i,s in enumerate(operations,1):
                    ctx["content_map"].append({"slide":i,"title":s["title"],"evidence":s.get("evidence",[]),
                                               "role":s.get("role"),"notes":s["notes"],"change":"generated"})
                targets=set()
            else:
                allowed=pick(ws,("allowed_slides","target_slides","edit_slides","target_slide"))
                if type(allowed) is int:
                    allowed=[allowed]
                if isinstance(allowed,list) and allowed and all(type(x) is int for x in allowed):
                    extra={e.get("slide") for e in operations}-set(allowed)
                    if extra:
                        raise ValueError(f"plan edits an unauthorized slide: {sorted(extra,key=str)}")
                official_edits=pick((order,),("edits","requested_edits"))
                def edit_sig(e):
                    return (e.get("slide"),e.get("shape_id"),e.get("shape_name"),e.get("expected"),e.get("text"))
                if isinstance(official_edits,list) and official_edits and all(
                    isinstance(e,dict) and all(k in e for k in ("slide","expected","text")) and
                    ("shape_id" in e or "shape_name" in e) for e in official_edits
                ):
                    if sorted(map(edit_sig,official_edits),key=str)!=sorted(map(edit_sig,operations),key=str):
                        raise ValueError("literal plan operations differ from actual workorder edits")
                from edit_native import edit_deck
                report=edit_deck(parent,operations,stage/"presentation.pptx")
                targets={e["slide"] for e in operations}
                for i in range(1,report["slide_count"]+1):
                    e=[x for x in operations if x["slide"]==i]
                    ctx["content_map"].append({"slide":i,"change":"edited" if e else "unchanged source",
                                              "evidence":sorted({r for x in e for r in x.get("evidence",[])})})
            ctx["changes"]=report
            deck=stage/"presentation.pptx"
            from pptx import Presentation
            actual_count=len(Presentation(deck).slides)
            if count is not None and actual_count!=count or limit is not None and actual_count>limit:
                raise ValueError("native slide count does not meet workorder")
            ctx["checks"].append({"editable_native_slide_count":actual_count})
            styles=pptx_styles(deck)
            if actual_template:
                if not pptx_styles(actual_template)<=styles:
                    raise ValueError("actual output does not inherit any declared template layout, master or theme")
                ctx["checks"].append({"actual_template_inheritance_checked":True})
            if parent and not pptx_styles(parent)<=styles:
                raise ValueError("starting deck lost native master, layout or theme material")
            warnings=report.get("warnings",[]) if isinstance(report,dict) else []
            if warnings:
                ctx["issues"].extend(warnings)
            for slide in report.get("slides",[]):
                ctx["issues"].extend(f"Slide {slide.get('slide')}: {w}" for w in slide.get("warnings",[]))
            rendered=render_pptx(deck,stage)
            ctx["render"]=rendered
            if len(rendered["pages"])!=actual_count:
                raise ValueError("rendered PDF page count differs from editable slide count")
            for visible in rendered["pages"]:
                for finding in visible["issues"]:
                    ctx["issues"].append(f"PDF slide {visible['page']}: {finding}")
            if parent:
                parent_render=render_pptx(parent,stage/"parent-render","parent")
                diffs=compare_pages(parent_render,rendered,targets)
                ctx["changes"]["visual_diff"]=diffs
                changed_natively={e["slide"] for e in report.get("edits",[]) if e.get("changed")}
                for row in diffs:
                    if not row["authorized"] and not row["pixels_unchanged"]:
                        ctx["issues"].append(f"Visual change outside authorized edit scope: page {row['slide']}")
                    if row["slide"] in changed_natively and row["pixels_unchanged"]:
                        ctx["issues"].append(f"Native edit on slide {row['slide']} was not visible in the rendered revision")
                texts={p["page"]:normalize(p["text"]) for p in rendered["pages"]}
                for edit in operations:
                    new=normalize(edit["text"])
                    if edit["expected"]!=edit["text"] and new and new not in texts.get(edit["slide"],""):
                        ctx["issues"].append(f"New editable text not fully recoverable from the PDF of slide {edit['slide']}")
                ctx["checks"].append({"unauthorized_visual_changes":[x["slide"] for x in diffs
                                     if not x["authorized"] and not x["pixels_unchanged"]]})
            else:
                for row,p in zip(operations,rendered["pages"]):
                    text=normalize(p["text"])
                    for k,val in [("title",row["title"]),*(("bullet",v) for v in row.get("bullets",[]))]:
                        content=normalize(val)
                        if content and content not in text:
                            ctx["issues"].append(f"Slide {p['page']}: planned {k} not fully recoverable from actual PDF")
            ctx["checks"].append({"render_backend":rendered["backend"],"pdf_pages":len(rendered["pages"])})
            status="partial" if ctx["issues"] else "ok"
        except FileNotFoundError as exc:
            status="missing_input"
            ctx["issues"].append(str(exc))
        except Exception as exc:
            status="partial" if (stage/"presentation.pptx").is_file() else "failed"
            ctx["issues"].append(f"{type(exc).__name__}: {exc}")
        for name,h in ctx["sources"].items():
            actual=root/name
            if not actual.is_file() or h["sha256"]!=file_hash(actual):
                ctx["issues"].append(f"Source unexpectedly changed: {name}")
                if status=="ok":
                    status="partial"
        dump(stage/"change-record.json",ctx["changes"])
        dump(stage/"time-plan.json",ctx.get("audience_and_time",{}))
        dump(stage/"content-map.json",ctx["content_map"])
        dump(stage/"audit.json",ctx)
        final,status=final_result(case,plan,ctx,stage,status)
        dump(stage/"result.json",final)
        inventory={path.relative_to(stage).as_posix():file_hash(path)
                   for path in sorted(stage.rglob("*")) if path.is_file()}
        dump(stage/"manifest.json",inventory)
        publish_revision(stage,out)
    print(json.dumps({"case_id":final.get("case_id"),"status":status,
                      "files":len(inventory),"exceptions":ctx["issues"]},ensure_ascii=False))
    return 0 if status=="ok" else 2


def verify(out):
    out=Path(out).resolve()
    known=read(out/"manifest.json")
    files={x.relative_to(out).as_posix():file_hash(x) for x in out.rglob("*")
           if x.is_file() and x!=out/"manifest.json"}
    differences=sorted(k for k in set(files)|set(known) if files.get(k)!=known.get(k))
    print(json.dumps({"changes_or_missing":differences,"checked":len(known)}))
    return int(bool(differences))


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    sub=ap.add_subparsers(dest="cmd",required=True)
    q=sub.add_parser("inspect")
    q.add_argument("--input",required=True)
    q=sub.add_parser("build")
    q.add_argument("--input",required=True);q.add_argument("--plan",required=True);q.add_argument("--out",required=True)
    q=sub.add_parser("verify")
    q.add_argument("--out",required=True)
    x=ap.parse_args()
    if x.cmd=="inspect":
        print(json.dumps(scan(Path(x.input).resolve()),ensure_ascii=False))
        return 0
    return verify(x.out) if x.cmd=="verify" else build(x.input,x.plan,x.out)

if __name__=="__main__":
    raise SystemExit(main())
