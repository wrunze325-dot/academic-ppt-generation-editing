"""Surgical text edits on genuine PPTX packages. Requires lxml."""
from copy import copy
from difflib import SequenceMatcher
from hashlib import sha256
from io import BytesIO
import os
from pathlib import Path, PurePosixPath
import shutil
from tempfile import NamedTemporaryFile
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

from lxml import etree

OPC = "http://schemas.openxmlformats.org/package/2006/"
OO = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
STRICT_OO = "http://purl.oclc.org/ooxml/officeDocument/relationships"
NAMESPACES = {
    "http://schemas.openxmlformats.org/presentationml/2006/main":
        ("http://schemas.openxmlformats.org/drawingml/2006/main", OO),
    "http://purl.oclc.org/ooxml/presentationml/main":
        ("http://purl.oclc.org/ooxml/drawingml/main", STRICT_OO),
}
MAIN_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
MAX_XML = 12_000_000
MAX_PACKAGE = 220_000_000
MAX_EDIT_TEXT = 8000
SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _q(ns, local):
    return f"{{{ns}}}{local}"


def _xml(pkg, name):
    info = pkg.getinfo(name)
    if info.file_size > MAX_XML:
        raise ValueError(f"XML part exceeds size cap: {name}")
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False,
                             no_network=True, remove_blank_text=False,
                             remove_comments=False, remove_pis=False, strip_cdata=False)
    tree = etree.parse(BytesIO(pkg.read(info)), parser)
    if tree.docinfo.doctype:
        raise ValueError("DTD markup is unsupported")
    return tree


def _index(pkg):
    infos = pkg.infolist()
    if len(infos) > 6000 or sum(x.file_size for x in infos) > MAX_PACKAGE:
        raise ValueError("presentation package exceeds resource limits")
    names = {}
    for x in infos:
        name = x.filename
        if (not name or name.startswith("/") or chr(92) in name or
                any(seg in {"", ".", ".."} for seg in name.rstrip("/").split("/")) or
                x.flag_bits & 1 or name.casefold() in names):
            raise ValueError("invalid, encrypted or ambiguous presentation ZIP part")
        folded = name.casefold()
        if "vbaproject" in folded or folded.startswith("_xmlsignatures/"):
            raise ValueError("macro-enabled or signed presentations are unsupported")
        names[folded] = name
    return names


def _part_name(source, target, names):
    if not target or chr(92) in target:
        raise ValueError("missing or invalid package relationship target")
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or uri.query or uri.fragment:
        raise ValueError("presentation and slide targets must be internal OPC parts")
    hits = set()
    for path in {uri.path, unquote(uri.path, errors="strict")}:
        if not path or chr(92) in path or "\0" in path or path.endswith("/"):
            raise ValueError("invalid internal package target")
        parent = source.split("/")[:-1] if source and not path.startswith("/") else []
        for seg in path.lstrip("/").split("/"):
            if seg in ("", "."):
                continue
            if seg == "..":
                if not parent:
                    raise ValueError("package target escapes root")
                parent.pop()
            else:
                parent.append(seg)
        key = "/".join(parent).casefold()
        if key in names:
            hits.add(names[key])
    if len(hits) != 1:
        raise ValueError("package relationship target absent or ambiguous")
    return hits.pop()


def _relationships(pkg, source, names):
    if source:
        part = PurePosixPath(source)
        relpart = str(part.parent / "_rels" / (part.name + ".rels"))
    else:
        relpart = "_rels/.rels"
    root = _xml(pkg, names[relpart.casefold()]).getroot()
    ns = OPC + "relationships"
    if root.tag != _q(ns, "Relationships"):
        raise ValueError("invalid package relationship XML")
    result = {}
    for rel in root.findall(_q(ns, "Relationship")):
        key = rel.get("Id")
        if not key or key in result:
            raise ValueError("duplicate or missing relationship identifier")
        result[key] = rel
    return result


def _internal(rel, source, names):
    if rel.get("TargetMode", "Internal") != "Internal":
        raise ValueError("external presentation or slide relationship")
    return _part_name(source, rel.get("Target"), names)


def _slide_parts(pkg, names):
    rels = _relationships(pkg, "", names)
    matches = [x for x in rels.values() if x.get("Type") in
               {f"{OO}/officeDocument", f"{STRICT_OO}/officeDocument"}]
    if len(matches) != 1:
        raise ValueError("package must identify exactly one main presentation")
    main = _internal(matches[0], "", names)
    ct = _xml(pkg, names["[content_types].xml"]).getroot()
    ct_ns = OPC + "content-types"
    if ct.tag != _q(ct_ns, "Types"):
        raise ValueError("invalid package content types")
    overrides = {}
    for item in ct:
        content_type = item.get("ContentType", "")
        if any(x in content_type.casefold() for x in
               ("macroenabled", "vba", "digital-signature")):
            raise ValueError("macro-enabled or signed presentations are unsupported")
        if item.tag == _q(ct_ns, "Override"):
            path = (item.get("PartName") or "").lstrip("/").casefold()
            if not path or path in overrides:
                raise ValueError("invalid or duplicate content-type override")
            overrides[path] = content_type
    if overrides.get(main.casefold()) != MAIN_TYPE:
        raise ValueError("main part is not a macro-free PPTX presentation")
    root = _xml(pkg, main).getroot()
    p = etree.QName(root).namespace
    if p not in NAMESPACES or root.tag != _q(p, "presentation"):
        raise ValueError("unsupported presentation namespace")
    _, r = NAMESPACES[p]
    rels = _relationships(pkg, main, names)
    parts = []
    for sld in root.findall(f"{_q(p,'sldIdLst')}/{_q(p,'sldId')}"):
        rel = rels.get(sld.get(_q(r, "id")))
        if rel is None or rel.get("Type") != f"{r}/slide":
            raise ValueError("missing genuine slide relationship")
        part = _internal(rel, main, names)
        slide_type = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
        if overrides.get(part.casefold()) != slide_type:
            raise ValueError("relationship does not identify a slide part")
        parts.append(part)
    if len(set(parts)) != len(parts):
        raise ValueError("multiple slide positions point to one XML part")
    return parts, p


def _target(tree, p, selector, value):
    root = tree.getroot()
    if root.tag != _q(p, "sld"):
        raise ValueError("unexpected slide XML root")
    shape_tree = root.find(f"{_q(p,'cSld')}/{_q(p,'spTree')}")
    if shape_tree is None:
        raise ValueError("slide has no shape tree")
    picks = [x for x in shape_tree.iter(_q(p, "cNvPr")) if x.get(selector) == str(value)]
    if len(picks) != 1:
        raise ValueError(f"shape {selector}={value!r} needs one exact match; found {len(picks)}")
    nv = picks[0]
    shape = nv.getparent().getparent()
    if (shape.tag != _q(p, "sp") or
            any(etree.QName(x).localname == "AlternateContent" for x in shape.iterancestors())):
        raise ValueError("target must be a native text shape outside alternate content")
    body = shape.find(_q(p, "txBody"))
    if body is None:
        raise ValueError("target has no editable native text body")
    return nv.get("id"), nv.get("name"), body


def _paragraphs(body, a):
    result = []
    for para in body.findall(_q(a, "p")):
        line, nodes = [], []
        for child in para:
            if child.tag == _q(a, "r"):
                ts = child.findall(_q(a, "t"))
                if len(ts) != 1:
                    raise ValueError("ambiguous native text run")
                nodes.append(ts[0])
            elif child.tag == _q(a, "br"):
                line.append((nodes, child))
                nodes = []
            elif child.tag in {_q(a, "pPr"), _q(a, "endParaRPr")} or not isinstance(child.tag, str):
                continue
            else:
                raise ValueError("target has live fields or unsupported paragraph content")
        line.append((nodes, para.find(_q(a, "endParaRPr"))))
        result.append((para, line))
    if not result:
        raise ValueError("native text body has no paragraphs")
    return result


def _text(paras):
    return "\n".join("\v".join("".join(n.text or "" for n in nodes)
                                for nodes, _ in line) for _, line in paras)


def _style(node, a):
    style = node.getparent().find(_q(a, "rPr"))
    return None if style is None else (
        tuple(sorted(style.attrib.items())), tuple(etree.tostring(c, method="c14n", exclusive=True)
                                                   for c in style))


def _set_text(node, value):
    if (node.text or "") != value:
        node.text = value
        if value.strip() != value and node.get(SPACE) != "preserve":
            node.set(SPACE, "preserve")


def _replace_segment(para, nodes, anchor, new, a):
    old = "".join(node.text or "" for node in nodes)
    if old == new:
        return
    if not nodes:
        run = etree.Element(_q(a, "r"))
        if anchor is None:
            para.append(run)
        else:
            anchor.addprevious(run)
        _set_text(etree.SubElement(run, _q(a, "t")), new)
        return
    if len(nodes) == 1 or not old:
        _set_text(nodes[0], new)
        return
    ranges, pos = [], 0
    for i, node in enumerate(nodes):
        end = pos + len(node.text or "")
        if end > pos:
            ranges.append((i, pos, end))
        pos = end
    chosen = [[] for _ in nodes]
    for kind, i0, i1, j0, j1 in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        touched = [(i, lo, hi) for i, lo, hi in ranges if lo < i1 and i0 < hi]
        if kind == "equal":
            for i, lo, hi in touched:
                chosen[i].append(old[max(lo,i0):min(hi,i1)])
        elif kind == "delete":
            continue
        else:
            if kind == "insert":
                touched = [(i, lo, hi) for i, lo, hi in ranges if lo <= i0 <= hi]
            if not touched or len({_style(nodes[i], a) for i, _, _ in touched}) > 1:
                raise ValueError("replacement crosses unequal text-run styles; split the edit")
            chosen[touched[0][0]].append(new[j0:j1])
    for node, fragments in zip(nodes, chosen):
        _set_text(node, "".join(fragments))


def _apply(paras, message, a):
    rows = message.split("\n")
    if len(rows) != len(paras) or any(len(x.split("\v")) != len(line)
                                     for x, (_, line) in zip(rows, paras)):
        raise ValueError("edit must retain the existing paragraph and soft-break structure")
    for row, (para, line) in zip(rows, paras):
        for message, (nodes, anchor) in zip(row.split("\v"), line):
            _replace_segment(para, nodes, anchor, message, a)
    if _text(_paragraphs(paras[0][0].getparent(), a)) != "\n".join(rows):
        raise RuntimeError("in-memory slide text did not match the requested edit")


def _digest(pkg, name):
    h = sha256()
    with pkg.open(name) as f:
        while data := f.read(131072):
            h.update(data)
    return h.hexdigest()


def edit_deck(base_path, edits, out_path):
    """Apply exact whole-shape edits without re-saving unrelated parts.

    `edits`: list of {slide (1-based), shape_id or shape_name, expected, text}.
    The expected/text strings use LF between paragraphs, VT for a soft break.
    Changing paragraph or soft-break structure and deleting fields is unsupported.
    """
    base = Path(base_path).resolve(strict=True)
    out = Path(out_path).resolve()
    if base == out or base.suffix.lower() != ".pptx" or out.suffix.lower() != ".pptx":
        raise ValueError("provide different source and output .pptx paths")
    if base.stat().st_size > MAX_PACKAGE:
        raise ValueError("source presentation exceeds resource limit")
    if not isinstance(edits, list) or not 1 <= len(edits) <= 200:
        raise ValueError("provide 1–200 explicit shape edits")
    trees, targets, evidence, checked = {}, set(), [], []
    with ZipFile(base) as src:
        names = _index(src)
        parts, p = _slide_parts(src, names)
        a, _ = NAMESPACES[p]
        for edit in edits:
            if not isinstance(edit, dict) or type(edit.get("slide")) is not int:
                raise ValueError("each edit must name a one-based integer slide")
            slide = edit["slide"]
            if not 1 <= slide <= len(parts):
                raise ValueError("edit names a slide outside the supplied deck")
            part = parts[slide-1]
            supplied = [key for key in ("shape_id", "shape_name") if key in edit]
            if len(supplied) != 1:
                raise ValueError("choose one shape_id or shape_name")
            val = edit[supplied[0]]
            by_id = supplied[0] == "shape_id"
            if ((by_id and (type(val) is not int or val < 0)) or
                    (not by_id and (not isinstance(val,str) or not val))):
                raise ValueError("shape_id must be an integer; shape_name must be exact text")
            before, after = edit.get("expected"), edit.get("text")
            if not all(isinstance(x,str) and len(x) <= MAX_EDIT_TEXT for x in (before,after)):
                raise ValueError("expected and text must be explicit strings of at most 8000 characters")
            if part not in trees:
                trees[part] = _xml(src, part)
            ident, name, body = _target(trees[part], p, "id" if by_id else "name", val)
            if not ident or (part, ident) in targets:
                raise ValueError("missing or repeated native shape target")
            targets.add((part, ident))
            paras = _paragraphs(body, a)
            if _text(paras) != before:
                raise ValueError(f"slide {slide}, shape {ident}: expected text does not match")
            _apply(paras, after, a)
            evidence.append({"slide":slide, "shape_id":ident, "shape_name":name,
                             "changed":before != after})
            checked.append((part, ident, after))

        changed = {parts[x["slide"]-1] for x in evidence if x["changed"]}
        replacement = {}
        for part in changed:
            tree = trees[part]
            xml = etree.tostring(tree, encoding="UTF-8", xml_declaration=True,
                                 standalone=tree.docinfo.standalone)
            replacement[part] = xml
        out.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=out.parent, prefix=".pptx-edit-", suffix=".pptx",
                                delete=False) as f:
            staging = Path(f.name)
        try:
            with ZipFile(staging, "w") as dst:
                dst.comment = src.comment
                for info in src.infolist():
                    part = info.filename
                    if part in replacement:
                        dst.writestr(copy(info), replacement[part])
                    else:
                        with src.open(info) as r, dst.open(copy(info), "w") as w:
                            shutil.copyfileobj(r, w, length=131072)
            with ZipFile(staging) as dst:
                if dst.namelist() != src.namelist():
                    raise RuntimeError("edited package member list changed")
                for part in src.namelist():
                    if part not in changed and _digest(dst, part) != _digest(src, part):
                        raise RuntimeError("an untouched package part changed")
                verified = {}
                for part, ident, expected in checked:
                    if part not in verified:
                        verified[part] = _xml(dst, part)
                        if verified[part].getroot().nsmap != trees[part].getroot().nsmap:
                            raise RuntimeError("selected slide namespaces changed")
                    _, _, body = _target(verified[part], p, "id", ident)
                    if _text(_paragraphs(body, a)) != expected:
                        raise RuntimeError("reopened slide text does not match the requested edit")
            os.replace(staging, out)
        finally:
            staging.unlink(missing_ok=True)
    return {"status":"complete", "path":str(out), "output":str(out),
            "slide_count":len(parts), "changed_parts":sorted(changed),
            "verified_untouched_parts":len(names)-len(changed), "edits":evidence}
