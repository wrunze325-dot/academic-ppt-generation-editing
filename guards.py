"""Checks shared by build and finish. No network or third-party dependencies."""
import xml.etree.ElementTree as ET
import csv, hashlib, json, math, re, unicodedata
from pathlib import Path
from oox import sha, q, allx, one, shapes, info, xml, rp


def require(condition, message):
    if not condition:
        raise ValueError(message)


def digest(path):
    h = hashlib.sha256()
    with Path(path).open('rb') as stream:
        for buf in iter(lambda: stream.read(1024 * 1024), b''):
            h.update(buf)
    return h.hexdigest()


def paths(casefile, plan):
    """Bind actual inputs, including sidecars; never scan sibling challenges."""
    casefile = Path(casefile).resolve()
    root = casefile.parent
    formal = root == Path('/input').resolve() and casefile.name == 'case.json'
    work = Path('/app/work').resolve() if formal else Path.cwd().resolve()
    files = [plan['base']]
    if formal:
        files.extend(p for p in root.rglob('*') if p.is_file())
    for page in plan['pages']:
        files.extend(r['file'] for r in page.get('refs', []))
        files.extend(op[k] for op in page.get('ops', []) for k in ('image','csv') if k in op)
    files.extend(plan.get('materials', []))
    files.extend(v['file'] for v in plan.get('constraints', {}).values())
    result = {}
    for item in files:
        f = Path(item).resolve()
        if formal:
            require(root in f.parents or work in f.parents, f'outside current input/work: {item}')
        require(f.is_file(), f'missing input: {item}')
        if str(f) not in result:
            result[str(f)] = digest(f)
    return result


def check_inputs(record):
    for name, original in record.items():
        require(Path(name).is_file() and digest(name) == original, 'source changed or missing: '+name)


def constraints(plan, deck):
    """Read exact values via JSON pointers instead of guessing work-order keys."""
    rows = []
    for key, spec in plan.get('constraints', {}).items():
        require(key in ('count','seconds','audience','mode','locked_pages'), 'unsupported constraint '+key)
        value = json.loads(Path(spec['file']).read_text('utf-8-sig'))
        ptr = spec['pointer']
        require(ptr.startswith('/'), 'expected JSON pointer')
        for token in ptr[1:].split('/'):
            token = token.replace('~1', '/').replace('~0', '~')
            value = value[int(token)] if isinstance(value,list) else value[token]
        if spec.get('unit') == 'minutes':
            require(key=='seconds' and type(value) in (float,int), 'minutes require numeric time')
            value *= 60
        require(key in plan and value == plan[key], f'work order mismatch for {key}: {value!r}')
        rows.append(dict(field=key,expected=value,**spec))
    limits = [plan['seconds']] + [x['seconds'] for x in plan['pages']]
    require(all(type(n) in (int,float) and math.isfinite(n) and n>0 for n in limits),'invalid time budget')
    if plan.get('preserve_order'):
        require([p.get('from') for p in plan['pages']] == list(range(1,len(deck.slides)+1)), 'source pages missing or reordered')
    for i in plan.get('locked_pages',[]):
        require(type(i)==int and 1<=i<=min(len(plan['pages']),len(deck.slides)), 'locked page out of range')
        page = plan['pages'][i-1]
        require(page.get('from')==i and not page.get('ops') and 'notes' not in page, f'p{i}: locked page modified')
    return rows


def reshape_text(shape, old, new):
    """Match one literal across adjacent runs. Never cross paragraphs, fields or breaks."""
    require(isinstance(old,str) and old and '\n' not in new, 'need single-line replacement')
    matches = []
    for para in allx(shape,'p:txBody/a:p'):
        groups = [[]]
        for child in para:
            node = one(child,'a:t') if child.tag == q('a:r') else None
            if node is not None:
                groups[-1].append(node)
            else:
                groups.append([])
        for group in groups:
            full = ''.join(t.text or '' for t in group)
            offsets = [m.start() for m in re.finditer('(?='+re.escape(old)+')',full)]
            matches.extend((group,pos) for pos in offsets)
    require(len(matches)==1,'not a unique run sequence; narrow the match or inspect the shape')
    group, start = matches[0]
    end, cursor, inserted = start+len(old), 0, False
    for t in group:
        original = t.text or ''
        stop = cursor + len(original)
        if stop > start and cursor < end and original:
            t.text = original[:max(0,start-cursor)] + ('' if inserted else new) + original[max(0,end-cursor):]
            inserted = True
        cursor = stop


def exact_quote(quote, content):
    # Whitespace may vary in PDF extraction; never turn '1 2' into '12'.
    def clean(v):
        return re.sub(r'\s+',' ',unicodedata.normalize('NFC',v).replace('−','-')).strip()
    x, y = clean(quote), clean(content)
    if not x:
        return False
    # A panel prefix, a truncated unit or the mantissa of an exponent isn't a quote.
    lo = r'(?<![A-Za-z\d])' if x[0].isascii() and x[0].isalnum() else ''
    hi = r'(?![A-Za-z\d])' if x[-1].isascii() and x[-1].isalnum() else ''
    if x[0].isdigit():
        lo += r'(?<![.\-+])(?<!\d,)'
    if x[-1].isdigit():
        hi += r'(?![.,]\d|\s*[%％‰])'
    return re.search(lo + re.escape(x) + hi, y) is not None


def read_cells(ref, path):
    """Bind exact row key + column header + expected value, not bag-of-numbers."""
    with path.open(encoding='utf-8-sig',newline='') as f:
        rows = list(csv.reader(f,delimiter=ref.get('delimiter','\t' if path.suffix.lower()=='.tsv' else ',')))
    require(rows and rows[0] and len(rows[0])==len(set(rows[0])), 'missing or ambiguous CSV header')
    records = []
    for spec in ref['cells']:
        key, col = rows[0].index(spec['key']), rows[0].index(spec['column'])
        hits = [(i,row) for i,row in enumerate(rows[1:],2) if len(row)>key and row[key]==spec['row']]
        require(len(hits)==1 and len(hits[0][1])==len(rows[0]), 'missing/ambiguous CSV record '+str(spec))
        i, row = hits[0]
        require(isinstance(spec['value'],str) and spec['value']==row[col], f'wrong value for {spec["row"]} / {spec["column"]}: expected {row[col]}')
        if 'unit' in spec:
            require(spec['unit'] and spec['unit']==_unit(spec['column']), 'expected exact unit from column header')
        records.append(dict(spec,record=i,column_number=col+1))
    require(records,'empty CSV binding')
    return records


def _unit(column):
    m = re.search(r'(?:\(([^()]+)\)|（([^（）]+)）)\s*$',column)
    return (m[1] or m[2]).strip() if m else ''


def accepted(ref):
    literals = [ref.get('quote','')] if ref['check']=='literal match' else []
    ext = Path(ref.get('file','')).suffix.lower()
    if literals and ext in ('.csv','.tsv'):
        sep = ref.get('delimiter','\t' if ext=='.tsv' else ',')
        literals = [' '.join(row) for row in csv.reader(literals[0].splitlines(),delimiter=sep)]
    for c in ref.get('verified_cells',[]):
        literals.append(c['value'])
        if _unit(c['column']) in ('%','％') and _NUMBER.fullmatch(c['value']):
            literals.append(c['value']+'%')
    return ' '.join(literals)


_NUMBER = re.compile(r'[+−-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?')
_QUANTITY = re.compile(
    r'(?<![\d.,])(' + _NUMBER.pattern + r')\s*'
    r'((?i:percentage[ -]points?|percent(?:age)?|p\.?p\.?)|个?百分点|[%‰]|'
    r'毫秒|秒|毫克|克|微克|厘米|毫米|毫升|[μnmckMGT]?(?:s|g|m|L|l|Hz|Pa|W|V|mol)|°[CF])'
    r'(?![A-Za-zμ/²³])')
_ALIASES = {'百分点':'pp','个百分点':'pp','percent':'%','percentage':'%','毫秒':'ms',
            '秒':'s','毫克':'mg','微克':'μg','克':'g','毫米':'mm','厘米':'cm','毫升':'mL'}
_FIG = re.compile(r'(?i)(?<![a-z])(fig(?:ure)?\.?|图|tab(?:le)?\.?|表)\s*([s]?\d+)'
                  r'(?:([a-z])|\s*\(([a-z])\)|\s*[,，]?\s*(?:panel|面板)\s*([a-z]))?(?![a-z\d])')
_UP = r'\b(?:rose|rises?|risen|increase[ds]?|grew|gain(?:ed|s)?|up)\b|上升|增加|提高|增长|提升|升高|升至|↑'
_DOWN = r'\b(?:fell|falls?|fallen|decrease[ds]?|drop(?:ped|s)?|decline[ds]?|reduce[ds]?|down)\b|下降|减少|降低|下滑|降至|↓'


def _figures(s):
    for m in _FIG.finditer(s):
        panel = m[3] or m[4] or m[5] or ''
        if re.match(r'\s*(?:[-–—,、/&]|and\b|和)\s*\(?[A-Za-z]\)?(?![A-Za-z])',s[m.end():]):
            panel = ''  # A range/list is not a single panel.
        yield ('fig' if m[1].lower().startswith(('f','图')) else 'table',
               m[2].lower(), panel.lower())


def _readings(s, row='', known=()):
    """Local cues only: no conversion, inferred baseline, or direction by adjective alone."""
    prev = 0
    for m in _QUANTITY.finditer(s):
        unit = m[2]
        if unit.lower().replace('.','') == 'pp' or unit.lower().startswith(('percentage ','percentage-')):
            unit = 'pp'
        unit = _ALIASES.get(unit,_ALIASES.get(unit.lower(),unit))
        before = re.split(r'[,;。；，!?\n]',s[prev:m.start()][-72:])[-1].strip()
        prev = m.end()
        # Limit entity matching to explicit groups or a simple label+predicate.
        group = re.search(r'(?i)\b(?:batch|group|arm|cohort)\s+([a-z0-9_-]+)|([a-z0-9_-]+)\s*组',before)
        label = row or (next(g for g in group.groups() if g) if group else '')
        # A heading like "Accuracy:" is not a group. Bare labels must be known rows.
        subject = re.search(r'(?:^|[:：]\s*|\band\s+)([A-Z][A-Za-z0-9_-]*)\s*(?:[:=：]|(?:was|is|took|had|has|rose|fell)\b)?$',before)
        if not label and subject and subject[1].lower() in known:
            label = subject[1]
        direction, pair = '', ()
        if not re.search(r'\b(?:not|never|no|without|versus|vs)\b|未|无|不|没有',before,re.I):
            # A higher than B and B lower than A are the same ordered comparison.
            comp = re.match(r'(?i)\s*(higher|lower)\s+than\s+(?:(?:group|arm|batch|cohort)\s+)?([a-z0-9_-]+)',s[m.end():])
            zh = re.search(r'([A-Za-z0-9_-]+)\s*组?\s*比\s*([A-Za-z0-9_-]+)\s*组?\s*(高|低)了?$',before)
            if zh:
                pair = (zh[1].lower(), zh[2].lower())
                if zh[3]=='低': pair=pair[::-1]
                label = ''
            elif comp and (label or subject):
                pair = ((label or subject[1]).lower(),comp[2].lower())
                if comp[1].lower()=='lower': pair=pair[::-1]
                label = ''
            else:
                for cue,sign in ((_UP,'up'),(_DOWN,'down')):
                    if re.search('(?:'+cue+r')\s*(?:了|约|至|到|为|by|of|to|:)?\s*$',before,re.I):
                        direction=sign
        yield m[1], unit, label.lower(), direction, pair


def science_review(text, refs):
    """Flag explicit contradictions worth reviewing, not a scientific verdict."""
    def clean(v):
        return unicodedata.normalize('NFC',v).translate(str.maketrans('−％（）µ','-%()μ'))
    quotes = [clean(r['quote']) for r in refs if r.get('check')=='literal match']
    figures = [item for s in quotes for item in _figures(s)]
    readings = [item for s in quotes for item in _readings(s)]
    for ref in refs:
        for cell in ref.get('verified_cells',[]):
            val = cell['value']
            if _NUMBER.fullmatch(val):
                val += ' '+_unit(cell['column'])
            readings.extend(_readings(clean(val),cell['row']))
    flags = []
    for kind,num,panel in _figures(clean(text)):
        ids = {(n,p) for k,n,p in figures if k==kind}
        panels = {p for n,p in ids if n==num}
        if ids and (not panels or (panel and '' not in panels and panel not in panels)):
            flags.append(f'check {kind}/panel {num}{panel} against citation: '+', '.join(sorted(n+p for n,p in ids)))
    known = {v[2] for v in readings if v[2]}
    for n,u,group,sign,pair in _readings(clean(text),known=known):
        units = {v[1] for v in readings if v[0]==n}
        if units and u not in units:
            flags.append(f'check unit {n} {u} against '+', '.join(sorted(units)))
            continue
        bound = [r for r in readings if r[:2]==(n,u)]
        labels = {v[2] for v in bound if v[2]}
        if group and labels and group not in labels:
            flags.append(f'check group {group} for {n} {u} against '+', '.join(sorted(labels)))
        signs = {v[3] for v in bound if v[3] and (not group or not v[2] or v[2]==group)}
        if sign and signs and sign not in signs:
            flags.append(f'check direction {sign} for {n} {u} against '+', '.join(sorted(signs)))
        pairs = {v[4] for v in bound if v[4]}
        if pair and pair[::-1] in pairs and pair not in pairs:
            flags.append(f'check comparison direction for {n} {u}: {pair[0]} vs {pair[1]}')
    return list(dict.fromkeys(flags))


def verify_preservation(base, saved, edits, plan):
    checked=[]
    for change, page, path in zip(edits,plan['pages'],saved.slides):
        src = change['original_page']
        if not src:
            continue
        prev = base.slides[src-1]
        require(prev==path, 'source slide correspondence changed')
        if not change['changes']:
            require(saved.raw[path]==base.orig[prev],f'untouched slide {src} changed')
            checked.append(src)
        if 'notes' not in page:
            note = saved.target(path,typ='notesSlide')
            if note:
                require(saved.raw[note]==base.orig.get(note),f'notes drift p{src}')
        if src in plan.get('locked_pages',[]):
            require(saved.raw.get(rp(path))==base.orig.get(rp(prev)),f'locked slide relationships changed p{src}')
        before = {int(info(s).get('id')):sha(xml(s)) for s in shapes(ET.fromstring(base.orig[prev]))}
        after = {int(info(s).get('id')):sha(xml(s)) for s in shapes(saved.get(path))}
        targeted = {z['id'] for z in change['changes']}
        targeted.update(z['replaced_id'] for z in change['changes'] if z.get('replaced_id') is not None)
        drift = [k for k,v in before.items() if k not in targeted and after.get(k)!=v]
        require(not drift,f'untargeted objects changed on p{src}: {drift}')
        change['unmodified_objects_checked']=len(before.keys()-targeted)
    return checked


def check_delivery(out, result, pages, audit, rendered):
    done = str(result.get('status','')).strip().lower() in ('ok','success','complete','completed','succeeded','done','passed')
    for field,name in [('editable_source','presentation.pptx'),('export_artifact','presentation.pdf')]:
        value = result.get(field)
        if isinstance(value,dict):
            value = value.get('path',value.get('file'))
        if done and field in result:
            require(value, 'missing '+field)
        if isinstance(value,str) and value:
            require(value in (name,'./'+name,'/app/output/'+name,str((out/name).resolve())) and (out/name).is_file(), 'artifact path mismatch: '+field)
    if done:
        require(rendered is not None,'no verified export')
        require(not any('Awaiting ' in str(v) for v in (result.get('exceptions') or [])), 'cannot mark unfinished review complete')
        require(all(p['sources'] for p in pages),'missing evidence, retain partial status')
    if rendered is None:
        return
    require([p['page'] for p in rendered['pages']]==list(range(1,len(pages)+1)),'render page coverage mismatch')
    for p in rendered['pages']:
        name = 'page-%02d.png'%p['page']
        require(p['preview']==name and digest(out/name)==p['png_sha256'],'wrong preview: '+name)
    require(rendered['deck_sha256']==audit['deck_sha256'] and rendered['pdf_sha256']==digest(out/'presentation.pdf'),'stale export')



def fill_values(page, refs):
    """Resolve explicit tokens from this page's checked references."""
    def fill(value, allowed):
        def repl(match):
            mode,rs,cs=match.groups()
            r,c=int(rs),int(cs)
            require(r in allowed and r<len(refs) and c<len(refs[r]['verified_cells']), 'cell outside bound evidence')
            cell=refs[r]['verified_cells'][c]
            if mode=='cell':return cell['value']
            if mode in ('row','column'):return cell[mode]
            require(cell.get('unit') and cell['unit']==_unit(cell['column']),'measure needs exact unit from column header')
            require(_NUMBER.fullmatch(cell['value']),'measure needs a plain numeric reading')
            return cell['value']+('' if cell['unit'] in ('%','％') else ' ')+cell['unit']
        result = re.sub(r'\{\{(cell|measure|row|column):(\d+):(\d+)\}\}',repl,value)
        require(not re.search(r'\{\{(?:cell|measure|row|column):',result),'invalid cell placeholder')
        return result
    indices = list(range(len(refs)))
    page['claim'] = fill(page['claim'],page.get('claim_refs',indices))
    if 'notes' in page:
        page['notes'] = fill(page['notes'],indices)
    for op in page.get('ops',[]):
        if 'text' in op:
            op['text'] = fill(op['text'],op.get('refs',indices))
        if 'rows' in op:
            op['rows'] = [[fill(str(v),op.get('refs',indices)) for v in row] for row in op['rows']]
