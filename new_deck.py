"""Generate editable academic slides from actual PowerPoint masters/layouts."""

from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

_PT = 12700
_TITLE = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
_BODY = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}
_IMAGE = {PP_PLACEHOLDER.PICTURE, PP_PLACEHOLDER.OBJECT}
_FOOT = {PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER}


def _presentation(path):
    if path is None:
        return Presentation()
    path = Path(path)
    if path.suffix.lower() == ".pptx":
        return Presentation(path)
    if path.suffix.lower() != ".potx":
        raise ValueError("template must be a real .pptx or .potx; no substitute was loaded")
    # POTX vs PPTX differs in the document part's content type. Convert that
    # one package declaration in memory, leaving slide masters/themes intact.
    stream = BytesIO()
    a = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
    b = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    with ZipFile(path) as src, ZipFile(stream, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "[Content_Types].xml":
                if a not in data:
                    raise ValueError("file does not declare an OOXML PowerPoint template")
                data = data.replace(a, b, 1)
            dst.writestr(info, data)
    return Presentation(stream)


def _ptypes(shapes, kinds):
    return [p for p in shapes if p.placeholder_format.type in kinds]


def _rect(shape):
    return tuple(int(v or 0) for v in (shape.left, shape.top, shape.width, shape.height))


def _overlap(a, b):
    x, y, w, h = a
    u, v, z, t = b
    return max(0, min(x+w, u+z)-max(x,u))*max(0, min(y+h,v+t)-max(y,v))


def _width(text):
    width = 0.0
    for c in text:
        if unicodedata.combining(c) or c in ("\u200d", "\ufe0f"):
            continue
        if unicodedata.east_asian_width(c) in ("W", "F"):
            width += 1.03
        elif c in " ilIjtfr.,:;!'|()[]":
            width += .34
        elif c in "mMWw@%":
            width += .90
        elif c.isupper() or c.isdigit():
            width += .68
        else:
            width += .57
    return width


def _line_count(text, capacity):
    total = 0
    for line in re.split(r"[\n\v]", text):
        # Whitespace, and boundaries between CJK characters, permit wrapping.
        tokens = re.findall(r"[\u2e80-\u9fff\uf900-\ufaff]|[^\s\u2e80-\u9fff\uf900-\ufaff]+|\s+", line)
        n, length = 1, 0.0
        for token in tokens:
            w = _width(token)
            if token.isspace():
                length += w if length else 0
            elif w > capacity:
                return float("inf")
            elif length + w > capacity:
                n, length = n + 1, w
            else:
                length += w
        total += n
    return total


def _style_size(layout, shape, role):
    elements = list(shape._element.xpath(".//a:defRPr[@sz]"))
    master_style = "titleStyle" if role == "title" else "bodyStyle"
    elements += layout.slide_master._element.xpath(
        f"./p:txStyles/p:{master_style}/a:lvl1pPr/a:defRPr[@sz]")
    for node in elements:
        value = int(node.get("sz")) / 100
        if value > 0:
            return value
    return 32 if role == "title" else 22


def _fit_rect(rect, texts, fontsize, minimum, margin=12, max_lines=None):
    _, _, w, h = rect
    if w <= 2*margin*_PT or h <= 2*margin*_PT:
        raise ValueError("text placeholder is too small")
    size = fontsize
    floor = min(fontsize, minimum)
    while size >= floor - 1e-9:
        extents = [_line_count(t, (w/_PT-2*margin-12*lvl)/(size*1.08))
                   for t, lvl in texts]
        height = size*1.22*sum(extents) + 4*(len(texts) - 1)
        if height <= h/_PT-2*margin and (max_lines is None or sum(extents) <= max_lines):
            return size, int(sum(extents))
        if size == floor:
            break
        size = max(floor, size - 1)
    raise ValueError("text will not fit without unsafe shrink or overflow; shorten/split the slide")


def _fit(layout, shape, role, texts):
    original = _style_size(layout, shape, role)
    if any(node.get("vert", "horz") != "horz"
           for node in shape._element.xpath(".//a:bodyPr")):
        raise ValueError("vertical text layout is not supported by this authoring path")
    size, lines = _fit_rect(_rect(shape), texts, original, 24 if role == "title" else 16,
                            margin=8 if role == "title" else 10,
                            max_lines=2 if role == "title" else None)
    return size, lines, original


def _bullets(spec):
    value = spec.get("bullets", [])
    if not isinstance(value, list):
        raise ValueError("bullets must be a list")
    out = []
    for item in value:
        text, level = (item.get("text"), item.get("level", 0)) if isinstance(item, dict) else (item, 0)
        if not isinstance(text, str) or not text.strip() or type(level) is not int or not 0 <= level <= 2:
            raise ValueError("use nonempty bullet text and levels 0 through 2")
        out.append((text, level))
    return out


def _text(shape, texts, size, original):
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    for i, (content, level) in enumerate(texts):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        p.text, p.level = content, level
        # Preserve template typography unless geometry required a visible change.
        if size != original:
            p.font.size = Pt(size)


def _image(item):
    spec = item if isinstance(item, dict) else {"path": item}
    if "path" not in spec:
        raise ValueError("each picture must point to an actual prevalidated file")
    path = Path(spec["path"])
    if not path.is_file() or path.stat().st_size > 64 * 1024 * 1024:
        raise ValueError("picture is missing or exceeds the 64 MiB asset limit")
    data = path.read_bytes()
    hash_ = sha256(data).hexdigest()
    if spec.get("sha256") is not None and hash_ != spec["sha256"]:
        raise ValueError("picture bytes no longer match the declared asset hash")
    with Image.open(BytesIO(data)) as image:
        w, h = image.size
        if w*h > 80_000_000:
            raise ValueError("picture exceeds the 80 million pixel safety limit")
        image.verify()
    caption = spec.get("caption", "")
    alt = spec.get("alt_text", spec.get("alt", caption))
    if not isinstance(caption, str) or not isinstance(alt, str):
        raise ValueError("picture caption/alt text must be a string")
    return data, hash_, (w, h), caption, alt


def _add_picture(slide, region, info):
    x, y, w, h = region
    data, hash_, (iw, ih), caption, alt = info
    available = h
    if caption:
        # Caption consumes real space taken out of the figure box.
        _, lines = _fit_rect((x,y,w,h), [(caption,0)], 11, 11, margin=7, max_lines=3)
        ch = (lines*14+10)*_PT
        available -= ch
        if available < 50*_PT:
            raise ValueError("caption leaves insufficient image space")
        textbox = slide.shapes.add_textbox(Emu(x), Emu(y+available), Emu(w), Emu(ch))
        textbox.text_frame.margin_top = Pt(3)
        textbox.text_frame.margin_bottom = Pt(3)
        _text(textbox, [(caption,0)], 11, None)
    factor = min(w/iw, available/ih)
    ww, hh = int(factor*iw), int(factor*ih)
    if min(ww, hh) < 18*_PT:
        raise ValueError("contained picture is too narrow to read; use a wider region")
    xx, yy = x+(w-ww)//2, y+(available-hh)//2
    shape = slide.shapes.add_picture(BytesIO(data), Emu(xx), Emu(yy), Emu(ww), Emu(hh))
    shape._element.nvPicPr.cNvPr.set("descr", alt)
    return {"sha256": hash_, "source_size_px": [iw,ih], "bounds_emu": [xx,yy,ww,hh],
            "fit": "contain (no cropping)", "caption": caption}


def _footer_samples(prs):
    cached = {}
    for slide in prs.slides:
        k = str(slide.slide_layout.part.partname)
        for shape in _ptypes(slide.placeholders, _FOOT):
            typ = shape.placeholder_format.type
            # A relative link in template slide XML cannot safely cross parts.
            if any(attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}")
                   for node in shape._element.iter() for attr in node.attrib):
                continue
            cached.setdefault(k, {}).setdefault(typ, []).append(shape)
    return cached


def _apply_footer(slide, footers, i):
    notes = []
    for typ, shapes in footers.items():
        if typ != PP_PLACEHOLDER.SLIDE_NUMBER and len({s.text for s in shapes}) != 1:
            notes.append(f"example slides disagree on {typ.name}; no slide-local value inferred")
            continue
        el = deepcopy(shapes[0]._element)
        if typ == PP_PLACEHOLDER.SLIDE_NUMBER:
            fields = el.xpath(".//a:fld[@type='slidenum']/a:t")
            if not fields:
                notes.append("literal sample slide number was not transferred")
                continue
            for t in fields:
                t.text = str(i)
        id_ = max((s.shape_id for s in slide.shapes), default=1) + 1
        el.xpath(".//p:cNvPr")[0].set("id", str(id_))
        slide.shapes._spTree.insert_element_before(el, "p:extLst")
    return notes


def _layouts(prs, requested):
    layouts = [(mi, li, layout) for mi, m in enumerate(prs.slide_masters)
               for li, layout in enumerate(m.slide_layouts)]
    if requested is None:
        return layouts
    if type(requested) is int:
        found = [s for s in layouts if s[:2] == (0, requested)]
    elif isinstance(requested, str):
        found = [s for s in layouts if s[2].name == requested]
    elif isinstance(requested, dict):
        found = [s for s in layouts if s[:2] == (requested.get("master"), requested.get("layout"))]
    else:
        raise ValueError("layout must be exact name, index on master 0, or {master,layout} indexes")
    if len(found) != 1:
        raise ValueError("requested layout is missing or ambiguous on the actual template")
    return found


def _select(prs, requested, title, bullets, nimages, index):
    scores, problems = [], []
    for mi, li, layout in _layouts(prs, requested):
        titles = _ptypes(layout.placeholders, _TITLE)
        if not titles:
            continue
        tp = titles[0]
        bodies = _ptypes(layout.placeholders, _BODY) if bullets else [None]
        for bp in bodies:
            images = [p for p in _ptypes(layout.placeholders, _IMAGE)
                      if bp is None or p.placeholder_format.idx != bp.placeholder_format.idx]
            images.sort(key=lambda p: p.placeholder_format.type != PP_PLACEHOLDER.PICTURE)
            ip = images[:nimages]
            if len(ip) != nimages:
                continue
            regions = [_rect(p) for p in [tp, *([bp] if bp is not None else []), *ip]]
            if any(min(x,y,w,h) < 0 or w == 0 or h == 0 or
                   x+w > prs.slide_width+_PT or y+h > prs.slide_height+_PT for x,y,w,h in regions):
                continue
            if any(_overlap(a,b) > (2*_PT)**2 for j, a in enumerate(regions) for b in regions[:j]):
                continue
            reserved = _ptypes(layout.placeholders, _FOOT)
            if any(_overlap(a,_rect(f)) > (2*_PT)**2 for a in regions for f in reserved):
                continue
            # Ignore conventional full-slide backgrounds, but never lay new
            # content over a separately placed master/layout logo or label.
            safe = True
            for sh in [*layout.shapes, *layout.slide_master.shapes]:
                if sh.is_placeholder or not (sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP)
                             or sh.has_text_frame and sh.text.strip()):
                    continue
                r = _rect(sh)
                if r[2]*r[3] < .73*prs.slide_width*prs.slide_height and any(
                    _overlap(a,r) > max((4*_PT)**2, .04*r[2]*r[3]) for a in regions
                ):
                    safe = False
                    break
            if not safe:
                continue
            try:
                tf = _fit(layout,tp,"title",[(title,0)])
                bf = _fit(layout,bp,"body",bullets) if bp is not None else None
            except ValueError as exc:
                problems.append(str(exc))
                continue
            score = 5*(tf[0]/tf[2]) + (5*bf[0]/bf[2] if bf else 0)
            if bp is not None and bp.placeholder_format.type == PP_PLACEHOLDER.OBJECT:
                score += .55
            score += .3*sum(p.placeholder_format.type == PP_PLACEHOLDER.PICTURE for p in ip)
            score += 3*sum(a[2]*a[3] for a in regions[1:])/prs.slide_width/prs.slide_height
            if index == 1 and not nimages and len(bullets) <= 1 and tp.placeholder_format.type == PP_PLACEHOLDER.CENTER_TITLE:
                score += 2.1
            scores.append((score,mi,li,layout,tp,bp,ip,tf,bf))
    if not scores:
        detail = problems[0] if problems else "missing compatible non-overlapping native placeholders"
        raise ValueError(f"slide {index}: {detail}; adjust the plan or choose another actual layout")
    return max(scores,key=lambda s:s[0])[1:]


def generate(template_path, slides, out_path):
    """Create a new deck, not an edit of example slides.

    slides: [{title, bullets?: [text | {text, level}], notes?: text,
      layout?: exact_name | index | {master,layout},
      pictures?: [path | {path,sha256?,caption?,alt_text?}]}].
    Geometry is a conservative preflight, not a completed visual render check.
    """
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides must be a nonempty list")
    target = Path(out_path)
    if target.suffix.lower() != ".pptx":
        raise ValueError("output must be .pptx")
    if template_path is not None and Path(template_path).resolve() == target.resolve():
        raise ValueError("will not replace the original template")
    prs = _presentation(template_path)
    footers = _footer_samples(prs)
    samples = len(prs.slides)
    for elem in list(prs.slides._sldIdLst):
        prs.slides._sldIdLst.remove(elem)
        prs.part.drop_rel(elem.rId)
    report = []
    for i, spec in enumerate(slides,1):
        title = spec.get("title")
        notes = spec.get("notes", "")
        pictures = spec.get("pictures", [])
        if not isinstance(title,str) or not title.strip() or not isinstance(notes,str) or not isinstance(pictures,list):
            raise ValueError(f"slide {i}: nonempty title, text notes and a list of pictures required")
        bullets = _bullets(spec)
        mi, li, layout, tp, bp, ip, fit_title, fit_body = _select(
            prs,spec.get("layout"),title,bullets,len(pictures),i)
        slide = prs.slides.add_slide(layout)
        _text(slide.placeholders[tp.placeholder_format.idx],[(title,0)],fit_title[0],fit_title[2])
        if bp is not None:
            _text(slide.placeholders[bp.placeholder_format.idx],bullets,fit_body[0],fit_body[2])
        p_records = [_add_picture(slide,_rect(p),_image(a)) for p,a in zip(ip,pictures)]
        warnings = _apply_footer(slide,footers.get(str(layout.part.partname),{}),i)
        if notes:
            nf = slide.notes_slide.notes_text_frame
            if nf is None:
                raise ValueError(f"slide {i}: actual notes master has no writable notes placeholder")
            nf.text = notes
        report.append({"slide": i, "title": title, "layout": layout.name, "master": mi, "layout_index": li,
                       "title_font_pt":fit_title[0], "body_font_pt":fit_body[0] if fit_body else None,
                       "notes_preserved":bool(notes), "pictures":p_records, "warnings":warnings})
    target.parent.mkdir(parents=True,exist_ok=True)
    prs.save(target)
    return {"output":target.name, "template_used":template_path is not None,
            "template_sample_slides_replaced":samples, "slide_count":len(report),
            "size_emu":[int(prs.slide_width),int(prs.slide_height)], "slides":report,
            "geometry_check":"conservative placeholder preflight; inspect real rendered previews"}
