"""Compile a source-bound plan, keep a revision trail, and verify exported surfaces."""
import csv, datetime, io, os, shutil, subprocess, sys, tempfile, unicodedata
from oox import *
import guards, delivery, layout

def read(f): return json.loads(Path(f).read_text('utf-8-sig'))
def dump(f,data):
    f=Path(f); tmp=f.with_suffix('.tmp'); tmp.write_text(json.dumps(data,ensure_ascii=False,indent=2,allow_nan=False),'utf8'); tmp.replace(f)
def need(ok,msg):
    if not ok: raise ValueError(msg)
def norm(t): return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(t))).replace('−','-')
def cmd(args,timeout=60):
    p=subprocess.run([str(x) for x in args],capture_output=True,timeout=timeout)
    if p.returncode: raise RuntimeError(str(args[0])+' '+p.stderr.decode('utf8','replace')[-500:])
    return p.stdout.decode('utf8','replace')
def pdftext(f,n=None,mode="-layout"):
    if shutil.which('pdftotext'): return cmd(['pdftotext',mode,'-enc','UTF-8']+(['-f',n,'-l',n] if n else [])+[f,'-'])
    import fitz
    with fitz.open(f) as doc: return '\f'.join(pg.get_text() for i,pg in enumerate(doc,1) if n in (None,i))
def crop(f,page,box,dst):
    x,y,w,h=box; need(min(box)>=0 and min(w,h)>0 and x+w<=1.00001 and y+h<=1.00001,'invalid crop')
    if shutil.which('pdftoppm') and shutil.which('pdfinfo'):
        meta=cmd(['pdfinfo','-f',page,'-l',page,f]); m=re.search(r'size:\s+([\d.]+) x ([\d.]+) pts',meta)
        if m and not re.search(r'rot:\s+(90|180|270)',meta):
            W,H=[float(v)*3 for v in m.groups()]; cmd(['pdftoppm','-f',page,'-l',page,'-singlefile','-r',216,'-x',int(x*W),'-y',int(y*H),'-W',round(w*W),'-H',round(h*H),'-png',f,str(dst)[:-4]]); return
    import fitz
    with fitz.open(f) as doc:
        pg=doc[page-1]; W,H=pg.rect.width,pg.rect.height; pg.get_pixmap(clip=fitz.Rect(x*W,y*H,(x+w)*W,(y+h)*H),matrix=fitz.Matrix(3,3)).save(str(dst))
def lexical(s):
    s=unicodedata.normalize('NFKC',str(s)).replace('−','-')
    return set(re.findall(r'[+\-]?(?:\d{1,3}(?:,\d{3})+(?!\d)|\d+)(?:\.\d+)?(?:[eE][+\-]?\d+)?%?',re.sub(r'\s+%', '%',s)))

def evidence(ref,cache,hashes=None):
    f=Path(ref['file']).resolve(); need(f.is_file(),'missing source '+str(f)); page=ref.get('page'); key=(f,page)
    need(ref.get('locator'),'supply locator for '+str(f)); ext=f.suffix.lower()
    if key not in cache:
        if ext=='.pdf':
            need(isinstance(page,int) and page>0,'physical PDF page required')
            try: t=pdftext(f,page)
            except Exception: t=''
        elif ext in ('.pptx','.potx'):
            deck=Deck(f); need(page and 0<page<=len(deck.slides),'source slide number'); t=text(deck.get(deck.slides[page-1]))
        elif ext in ('.png','.jpg','.jpeg'): t=''
        else: t=f.read_text('utf-8-sig')
        cache[key]=(t,hashes[str(f)] if hashes is not None else guards.digest(f))
    t,digest=cache[key]; excerpt=ref.get('quote',''); state='visual review required'
    if excerpt and guards.exact_quote(excerpt,t): state='literal match'
    elif excerpt and norm(t): state='quote not found'
    cells=guards.read_cells(ref,f) if 'cells' in ref else []
    if cells and not excerpt: state='cell match'
    if ref.get('visual_check') and state=='visual review required': state='agent visual check: '+ref['visual_check']
    return dict(ref,sha256=digest,check=state,verified_cells=cells)

def checkboxes(d,path,x,num,warn):
    bs=[]; W,H=d.wh
    for s in shapes(x):
        b=d.box(s,path); sid=info(s).get('id')
        if not b: continue
        a,c,w,h=b
        if min(a/W,c/H,1-(a+w)/W,1-(c+h)/H)<-0.003: warn.append(f'p{num} #{sid}: outside canvas')
        if not (text(s).strip() or s.tag==q('p:pic')) or w*h<=0: continue
        for j,(l,t,r,u) in bs:
            intersect=max(0,min(a+w,l+r)-max(a,l))*max(0,min(c+h,t+u)-max(c,t))
            if intersect>0.04*min(w*h,r*u): warn.append(f'p{num} #{j}/#{sid}: inspect overlap')
        bs.append((sid,b))
        runs=allx(s,'p:txBody/a:p/a:r/a:rPr'); pt=max([int(r.get('sz','0'))/100 for r in runs]+[0])
        if pt:
            import math
            lines=sum(max(1,math.ceil(sum(1 if unicodedata.east_asian_width(ch) in 'WF' else .52 for ch in line)*pt/max(w/12700-12,1))) for line in text(s).split('\n'))
            if lines*pt*1.1>h/12700: warn.append(f'p{num} #{sid}: possible text overflow')

def apply(d,x,path,op,refs):
    before=''; style={k:op[k] for k in ('pt','bold','color','font') if k in op}; b=layout.place_caption(d,x,op); slot=None
    if b is not None:
        need(len(b)==4 and min(b)>=0 and min(b[2:])>0 and max(b[0]+b[2],b[1]+b[3])<=1.00001,'invalid box '+str(b)); b=[round(v*d.wh[i%2]) for i,v in enumerate(b)]
    if 'slot' in op:
        ly=d.target(path,typ='slideLayout'); slot=next((s for s in shapes(d.get(ly)) if idx(s)==str(op['slot'])),None); need(slot is not None,'unknown layout slot '+str(op['slot'])); b=b or d.box(slot,ly)
    s=None
    if 'id' in op:
        s=next((s for s in shapes(x) if info(s).get('id')==str(op['id'])),None); need(s is not None,'unknown id '+str(op['id'])); before=text(s); b=b or d.box(s,path)
        if 'expect' in op: need(op['expect']==before,'stale shape: '+before[:120])
    elif slot is not None: s=next((a for a in shapes(x) if idx(a)==idx(slot)),None)
    if s is not None: before=text(s)
    replaced_id=None
    if op.get('remove'):
        need(s is not None and 'expect' in op,'remove needs id and expect'); tree(x).remove(s); return dict(id=op['id'],before=before,after=None)
    if 'image' in op or 'csv' in op or 'rows' in op:
        need(b,'need box or resolved slot'); need(s is None or op.get('replace') is True,'occupied slot: replace explicitly')
        if s is not None:
            replaced_id=int(info(s).get('id')); tree(x).remove(s)
        if 'image' in op:
            f=Path(op['image']); blob=f.read_bytes(); s=d.picture(x,path,b,blob,op['alt'])
        else:
            rows=op.get('rows')
            if 'csv' in op:
                rows=list(csv.reader(io.StringIO(Path(op['csv']).read_text('utf-8-sig')),delimiter=op.get('delimiter',',')))
                rows=[[rows[i][j] for j in op.get('cols',range(len(rows[0])))] for i in op.get('take',range(len(rows)))]
            s=table(x,b,rows,op.get('pt',16),compact=op.get('compact',False))
    elif 'cell' in op:
        i,j=op['cell']; tx=one(allx(allx(s,'.//a:tr')[i],'a:tc')[j],'a:txBody'); ts=allx(tx,'.//a:t'); need(ts and text(tx)==op['old'],'cell mismatch'); ts[0].text=str(op['text'])
        for a in ts[1:]: a.text=''
    elif 'old' in op:
        guards.reshape_text(s,op['old'],op['text'])
    else:
        if s is None:
            need(slot is not None or b,'text needs slot or box'); s=newshape(x,op.get('name','Text'),slot=ph(slot) if slot is not None else None); sp=add(s,'p:spPr')
            if slot is None or op.get('box'): setrect(sp,b)
            if slot is None: one(s,'p:nvSpPr/p:cNvSpPr').set('txBox','1')
        need(s.tag==q('p:sp'),'not an editable text shape'); write_text(s,op['text'],**style)
    return dict(id=int(info(s).get('id')),replaced_id=replaced_id,before=before,after=text(s),refs=op.get('refs',list(range(len(refs)))),asset_sha256=sha(Path(op['image']).read_bytes()) if 'image' in op else None)

def fingerprint(record):
    return sha(json.dumps(record,sort_keys=True,ensure_ascii=False,separators=(',',':'),allow_nan=False).encode('utf8'))

def script(pages,audit):
    """A short rehearsal script, produced from saved notes, not a second set of claims."""
    def stamp(n):
        n=round(n); return f'{n//60:02d}:{n%60:02d}'
    t=0; rows=['# '+str(audit['case_id'])+' · 逐页讲稿与证据','']
    for page,change in zip(pages,audit['edits']):
        end=t+page['seconds']; n=page['page']
        rows += [f"## {n} · {page['role']} · {stamp(t)}–{stamp(end)}",'',page['claim'],'',page['notes'] or '（缺少备注）','']
        for i,r in enumerate(page['sources']):
            label='主张' if i in page['claim_refs'] else '补充'
            ids=[str(c['id']) for c in page['object_sources'] if i in c['refs']]
            line=f"- {label}：{Path(r['file']).name}"
            if r.get('page'):line+=f" p. {r['page']}"
            line+=' · '+r['locator']+' · '+r['check']
            if ids:line+=' · 本轮对象 '+', '.join(ids)
            rows.append(line)
        if page['uncertainty']:rows.append('- 局限：'+str(page['uncertainty']))
        if page['numbers_to_review']:rows.append('- 待核数字：'+', '.join(page['numbers_to_review']))
        if change['reason']:rows.append('- 修改理由：'+change['reason'])
        rows.append(''); t=end
    return '\n'.join(rows)

def build(casefile,planfile,out):
    case=read(casefile); plan=read(planfile); out=Path(out)
    need(case.get('case_id') is not None and plan.get('case_id')==case['case_id'],'plan case_id missing or mismatched')
    if out.exists(): need(not any(out.iterdir()),'use a fresh empty revision directory; do not mix cases or stale artifacts')
    if any('panels' in page or any('old' in op and 'id' not in op for op in page.get('ops',[])) for page in plan['pages']):
        base=Deck(plan['base'])
        for i,page in enumerate(plan['pages'],1):
            try:layout.expand(base,page)
            except ValueError as err:raise ValueError(f'p{i}: {err}') from err
        del base
    sources=guards.paths(casefile,plan)
    out.mkdir(exist_ok=True,parents=True); deck=Path(plan['base']); d=Deck(deck); ids=list(d.ids); order=[]; pages=[]; cache={}; warnings=[]; edits=[]
    bindings=guards.constraints(plan,d)
    need(len(plan['pages'])==plan['count']>0,'wrong slide count'); need(sum(p['seconds'] for p in plan['pages'])<=plan['seconds'],'talk over budget')
    for num,original in enumerate(plan['pages'],1):
        p=copy.deepcopy(original)
        warnings.extend(f'p{num}: {msg}' for msg in p.get('layout_warnings',[]))
        need(p['claim'] and p['role'] and p['seconds']>0,'missing claim, role or time'); src=p.get('from'); refs=[evidence(r,cache,sources) for r in p['refs']]
        guards.fill_values(p,refs)
        if not refs: warnings.append(f'p{num}: missing evidence')
        for ref in refs:
            if ref['check'] in ('visual review required','quote not found'): warnings.append(f"p{num} {ref['locator']}: {ref['check']}")
        if src is not None:
            need(1<=src<=len(ids) and ids[src-1] not in order,'invalid/repeated source slide'); path,e=d.slides[src-1],ids[src-1]
        else:
            need(1<=p['layout']<=len(d.layouts),'bad layout index'); path,e=d.create(p['layout'])
        order.append(e); x=d.get(path); changes=[]; oldnotes=d.describe(path)['notes'] if src else None
        for op in p.get('ops',[]):
            c=apply(d,x,path,op,refs); changes.append(c)
            for i in c.get('refs',[]): need(0<=i<len(refs),'bad evidence index')
            anchors=[refs[i] for i in c.get('refs',[])]
            c['science_review']=guards.science_review(c.get('after') or op.get('alt',''),anchors)
            warnings.extend(f"p{num} #{c['id']}: {issue}" for issue in c['science_review'])
            literal=' '.join(guards.accepted(r) for r in anchors)
            c['unmatched_literals']=sorted(lexical(c.get('after',''))-lexical(literal))
            if c['unmatched_literals']: warnings.append(f"p{num} #{c['id']}: verify {c['unmatched_literals']} against bound evidence")
            if 'csv' in op:
                c['csv_sha256']=sha(Path(op['csv']).read_bytes())
                if c['csv_sha256'] not in [r['sha256'] for r in anchors]: warnings.append(f'p{num}: CSV is a derivative; audit transcription')
        if changes: d.put(path,x)
        if 'notes' in p:
            need(p['notes'].strip(),'blank notes'); note=p['notes']
            if p.get('cite_notes',True): note+='\n'+' | '.join(Path(r['file']).name+(' p.'+str(r['page']) if r.get('page') else '')+' '+r['locator'] for r in refs)
            d.notes(path,note)
        desc=d.describe(path)
        if not (p.get('notes') or '').strip() and not (src and desc['notes'] and any(kind(a)=='body' and text(a).strip() for a in shapes(d.get(d.target(path,typ='notesSlide'))))): warnings.append(f'p{num}: missing notes')
        checkboxes(d,path,x,num,warnings)
        proof=' '.join(guards.accepted(r) for r in refs)
        notes_text=p.get('notes',desc.get('notes') or '')
        citation=' | '.join(Path(r['file']).name+(' p.'+str(r['page']) if r.get('page') else '')+' '+r['locator'] for r in refs)
        if 'notes' not in p and citation and notes_text.endswith('\n'+citation):
            notes_text=notes_text[:-(len(citation)+1)]
        nums=lexical(text(x)+' '+p['claim']+' '+notes_text)
        flags=sorted(nums-lexical(proof))
        claim_refs=p.get('claim_refs',list(range(len(refs))))
        need(all(type(i)==int and 0<=i<len(refs) for i in claim_refs),'bad claim citation')
        claim_flags=sorted(lexical(p['claim'])-lexical(' '.join(guards.accepted(refs[i]) for i in claim_refs)))
        warnings.extend(f'p{num} claim: {issue}' for issue in guards.science_review(p['claim'],[refs[i] for i in claim_refs]))
        warnings.extend(f'p{num} notes: {issue}' for issue in guards.science_review(notes_text,refs))
        if claim_flags: warnings.append(f'p{num}: check claim against its specific references: {claim_flags}')
        if flags: warnings.append(f'p{num}: reconcile numbers '+','.join(flags))
        pages.append(dict(page=num,original_page=src,reason=p.get('reason',''),object_sources=[{'id':c['id'],'refs':c.get('refs',[])} for c in changes if c.get('after') is not None],claim_refs=claim_refs,claim_numbers_to_review=claim_flags,role=p['role'],claim=p['claim'],seconds=p['seconds'],layout=desc['layout'],sources=refs,notes=desc['notes'],objects=desc['shapes'],uncertainty=p.get('uncertainty',[]),numbers_to_review=flags))
        edits.append(dict(page=num,original_page=src,reason=p.get('reason',''),changes=changes,old_sha256=sha(d.orig[path]) if src else None,new_sha256=sha(d.raw[path]),notes_updated='notes' in p,previous_notes=oldnotes if 'notes' in p else None))
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        target=Path(tmp)/'presentation.pptx'; d.save(target,order); check=Deck(target); need(len(check.slides)==len(pages),'round trip slide count')
        protected=[k for k in d.orig if k.startswith(('ppt/slideLayouts/','ppt/slideMasters/','ppt/theme/'))]
        need(all(check.raw.get(k)==d.orig[k] for k in protected),'master/layout/theme drift')
        for path in check.slides:
            need(check.target(path,typ='slideLayout') in check.layouts,'broken layout'); check.describe(path)
        retained=guards.verify_preservation(d,check,edits,plan)
        dst=out/'presentation.pptx'; target.replace(dst)
    audit=dict(input_hashes=sources,verified_unchanged_pages=retained,work_order_checks=bindings,time_utc=datetime.datetime.now(datetime.timezone.utc).isoformat(),case_id=case['case_id'],case_fingerprint=fingerprint(case),plan_fingerprint=fingerprint(plan),evidence_fingerprint=fingerprint(pages),base=str(deck),base_sha256=sha(deck.read_bytes()),deck_sha256=sha(dst.read_bytes()),plan_sha256=sha(Path(planfile).read_bytes()),protected_parts_equal=len(protected),original_count=len(ids),omitted_pages=[i+1 for i,e in enumerate(ids) if e not in order],edits=edits,warnings=warnings)
    dump(out/'changes.json',audit); dump(out/'evidence.json',pages); dump(out/'plan.json',plan)
    draft=dict(case_id=case['case_id'],status='partial',editable_source='presentation.pptx',export_artifact=None,
               content_map=pages,compliance_checks={'time_seconds':sum(p['seconds'] for p in pages),'budget_seconds':plan['seconds'],'unchanged_pages':retained,'work_order_checks':bindings,'slide_count':len(pages),'protected_parts_equal':len(protected),'rendered':False},
               exceptions=['Awaiting export, scientific and contract review']+warnings)
    dump(out/'result.json',draft)
    (out/'talk.md').write_text(script(pages,audit),encoding='utf8')
    print(json.dumps(dict(pages=len(pages),warnings=warnings,protected=len(protected),sha256=audit['deck_sha256']),ensure_ascii=False))

def find_office():
    """Prefer the installed renderer; support common off-PATH installations."""
    names=[shutil.which(n) for n in ('soffice','libreoffice')]
    names += ['/usr/bin/soffice','/usr/local/bin/soffice','/usr/bin/libreoffice',
              '/opt/libreoffice/program/soffice','/Applications/LibreOffice.app/Contents/MacOS/soffice']
    if os.name=='nt':
        names += [str(Path(os.environ[k])/'LibreOffice'/'program'/'soffice.exe')
                  for k in ('ProgramFiles','ProgramFiles(x86)') if os.environ.get(k)]
    return next((n for n in names if n and Path(n).is_file() and os.access(n,os.X_OK)),None)

def visible_ink(preview,pdf,index):
    # Low-resolution content check only; do not conflate extractable text with visible pixels.
    try:
        import fitz
    except ImportError:
        if not shutil.which('pdftoppm'): return None
        raw=subprocess.run(['pdftoppm','-f',str(index),'-l',str(index),'-singlefile',
                            '-scale-to','128',str(pdf)],capture_output=True,check=True,timeout=25).stdout
        header=re.match(br'^P6\s+(\d+)\s+(\d+)\s+255[\t\r ]*\n',raw)
        if not header: return None
        data=raw[header.end():]
        if len(data)!=3*int(header[1])*int(header[2]): return None
        return data!=data[:3]*(len(data)//3)
    with fitz.open(pdf) as d:
        pg=d[index-1]
        ratio=min(1,128/max(pg.rect.width,pg.rect.height))
        pix=pg.get_pixmap(matrix=fitz.Matrix(ratio,ratio),colorspace=fitz.csRGB,alpha=False)
        data=pix.samples
        return data!=data[:3]*(len(data)//3)

def physical_pdf_pages(pdf):
    if shutil.which('pdfinfo'):
        m=re.search(r'^Pages:\s+(\d+)\s*$',cmd(['pdfinfo',pdf]),re.M)
        need(m,'cannot read PDF physical page count')
        return int(m[1])
    import fitz
    with fitz.open(pdf) as d: return len(d)

def render(out,existing=None):
    out=Path(out).resolve()
    deck=out/'presentation.pptx'
    final=out/'presentation.pdf'
    audit=read(out/'changes.json')
    need(sha(deck.read_bytes())==audit['deck_sha256'],'changed deck, rebuild')
    need(not any((out/f).exists() for f in ('render.json','verification.json')),
         'render already recorded; create a fresh revision for a new export')
    need(not list(out.glob('page-*.png')),'stale previews present; start a fresh revision')
    if not existing: need(not final.exists(),'stale PDF present; start a fresh revision')
    with tempfile.TemporaryDirectory(dir=out,prefix='.export-') as td:
        stage=Path(td)
        pdf=stage/'presentation.pdf'
        if existing:
            need(final.is_file(),'external export missing; retain partial')
            engine=str(existing)
            shutil.copyfile(final,pdf)
            provenance='external export supplied; manually verify same native deck'
        else:
            office=find_office()
            need(office,'no Office renderer; retain partial result')
            engine=cmd([office,'--version'],10).strip()
            need(engine,'renderer version unavailable')
            cmd([office,'-env:UserInstallation='+(stage/'office-profile').as_uri(),'--headless',
                 '--convert-to','pdf','--outdir',stage,deck],120)
            provenance='real LibreOffice export from verified PPTX'
        need(pdf.is_file() and pdf.stat().st_size>8,'renderer produced no PDF; retain partial')
        with pdf.open('rb') as fp: need(fp.read(5)==b'%PDF-','invalid PDF; retain partial')
        pages=read(out/'evidence.json')
        n=physical_pdf_pages(pdf)
        need(n==len(pages),f'page count {n} != {len(pages)}')
        alltext=pdftext(pdf)
        strings=alltext.split('\f')
        if len(strings)==n+1 and not strings[-1].strip(): strings.pop()
        if len(strings)!=n: strings=[pdftext(pdf,i).rstrip('\f') for i in range(1,n+1)]
        fonts=None
        if shutil.which('pdffonts'):
            try: fonts=cmd(['pdffonts',pdf])
            except (RuntimeError,subprocess.TimeoutExpired): pass
        if not fonts:
            try:
                import fitz
                with fitz.open(pdf) as doc: fonts=sorted({f[3] for page in doc for f in page.get_fonts()})
            except (ImportError,ValueError): pass
        checks=[]
        raw_strings=None
        for i,(page,t) in enumerate(zip(pages,strings),1):
            name=f'page-{i:02}.png'; preview=stage/name
            if shutil.which('pdftoppm'):
                cmd(['pdftoppm','-f',i,'-l',i,'-singlefile','-scale-to',1400,'-png',pdf,preview.with_suffix('')])
            else:
                crop(pdf,i,[0,0,1,1],preview)
            need(preview.is_file(),f'p{i}: preview missing; retain partial')
            kind,wp,hp=size(preview.read_bytes())
            need(kind.lower()=='png' and wp>0 and hp>0,f'p{i}: bad preview')
            ink=visible_ink(preview,pdf,i)
            need(ink is not False or not page['objects'],f'p{i}: blank rendered page with native objects; retain partial')
            def misses(o, extracted):
                return any(norm(line) not in extracted for line in o['text'].splitlines() if norm(line))
            nt=norm(t)
            layout_misses=[o for o in page['objects'] if misses(o,nt)]
            missing=[o['id'] for o in layout_misses]
            recovered=[]
            if layout_misses and shutil.which('pdftotext'):
                if raw_strings is None:
                    try:
                        raw_strings=pdftext(pdf,mode='-raw').split('\f')
                        if len(raw_strings)==n+1 and not raw_strings[-1].strip(): raw_strings.pop()
                        if len(raw_strings)!=n: raw_strings=[]
                    except (RuntimeError,subprocess.TimeoutExpired): raw_strings=[]
                if raw_strings:
                    rn=norm(raw_strings[i-1])
                    recovered=[o['id'] for o in layout_misses if not misses(o,rn)]
                    missing=[k for k in missing if k not in recovered]
            checks.append(dict(page=i,preview=name,dimensions=[wp,hp],png_sha256=sha(preview.read_bytes()),
                               unmatched_text_ids=missing,reading_order_matched_ids=recovered,pdf_text=t,visible_ink=ink))
        # Output marker is written last. Neither a failed converter nor a failed later page certifies previous files.
        need(sha(deck.read_bytes())==audit['deck_sha256'],'source changed during export')
        ren=dict(engine=engine,provenance=provenance,external=bool(existing),pdf_sha256=sha(pdf.read_bytes()),
                 deck_sha256=audit['deck_sha256'],fonts=fonts,pages=checks)
        for chk in checks: (stage/chk['preview']).replace(out/chk['preview'])
        pdf.replace(final)
        dump(out/'render.json',ren)
        draft=read(out/'result.json')
        if draft.get('status')=='partial' and draft.get('export_artifact') is None and isinstance(draft.get('compliance_checks'),dict):
            draft['export_artifact']=final.name
            draft['compliance_checks'].update(rendered=True,rendered_pages=len(checks),unmatched_text=[c['unmatched_text_ids'] for c in checks])
            draft['exceptions']=['Awaiting scientific, visual and contract review']+audit['warnings']
            dump(out/'result.json',draft)
        print('Rendered',len(checks),'pages; inspect render.json, PNGs and fonts.')

def finish(casefile,out,resultfile):
    out=Path(out); c=read(casefile); r=read(resultfile); contract=c['output_contract']; need(r.get('case_id')==c['case_id'],'case_id mismatch')
    delivery.validate(r,delivery.shape(contract))
    audit=read(out/'changes.json')
    need(audit['case_id']==c['case_id'] and audit.get('case_fingerprint')==fingerprint(c),'case input mismatch; rebuild from the correct case')
    need(audit.get('plan_fingerprint')==fingerprint(read(out/'plan.json')),'foreign or modified plan')
    need(audit.get('evidence_fingerprint')==fingerprint(read(out/'evidence.json')),'foreign or modified evidence')
    need(audit['deck_sha256']==sha((out/'presentation.pptx').read_bytes()),'stale deck')
    guards.check_inputs(audit['input_hashes'])
    ren=read(out/'render.json') if (out/'render.json').exists() else None
    guards.check_delivery(out,r,read(out/'evidence.json'),audit,ren)
    report=delivery.reconcile(out,r,read(out/'evidence.json'),read(out/'plan.json'),audit,ren,contract)
    if (out/'talk.md').exists():
        need((out/'talk.md').read_text('utf8')==script(read(out/'evidence.json'),audit),'stale rehearsal script')
        report['talk_sha256']=guards.digest(out/'talk.md')
    dump(out/'result.json',r)
    report['result_sha256']=guards.digest(out/'result.json')
    report['files']=delivery.inventory(out,ren)
    dump(out/'verification.json',report)
    print('Verified deck, page records and contract. Review scientific interpretation and visual quality separately.')

def finalize(casefile,out,reviewfile):
    # Preserve the generated evidence rather than transcribing maps in a model response.
    out=Path(out); review=read(reviewfile); draft=read(out/'result.json')
    need(review.get('case_id')==draft['case_id'],'wrong review case')
    need(review.get('status') and 'exceptions' in review,'provide reviewed status and exceptions')
    need(not {'content_map','editable_source','export_artifact'}.intersection(review),'do not overwrite generated bindings')
    checks=review.pop('compliance_checks',{})
    need(isinstance(checks,dict),'review checks must be an object')
    draft['compliance_checks'].update(checks); draft.update(review)
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        candidate=Path(tmp)/'candidate.json'; dump(candidate,draft); finish(casefile,out,candidate)

def seed(casefile,base,seconds,output):
    """Local edit starter: preserve every slide, never invent time or evidence."""
    need(not Path(output).exists(),'choose a new plan path')
    case=read(casefile); original=Deck(base); pages=[]
    need(original.slides,'seed requires a starting deck with slides')
    for i,path in enumerate(original.slides,1):
        page=original.describe(path)
        title=next((s['text'] for s in page['shapes'] if s['type'] in ('title','ctrTitle')), '')
        pages.append(dict(page_source_title=title,role='',claim='',seconds=0,refs=[],ops=[],**{'from':i}))
    dump(output,dict(case_id=case['case_id'],base=str(Path(base).resolve()),count=len(pages),seconds=float(seconds),audience='',preserve_order=True,locked_pages=[],pages=pages))
    print('Draft only. Fill claims, roles, seconds and references; keep notes absent on untouched slides.')

def compare(first,second,output):
    """Join revisions by original slide number if one is based on the other."""
    a,b=map(Path,(first,second)); ra,rb=[read(p/'render.json') for p in (a,b)]; ca,cb=[read(p/'changes.json') for p in (a,b)]
    need(all(r['deck_sha256']==c['deck_sha256']==sha((p/'presentation.pptx').read_bytes()) for r,c,p in [(ra,ca,a),(rb,cb,b)]),'render or source changed')
    need(ca['case_id']==cb['case_id'] and ca.get('case_fingerprint') and ca['case_fingerprint']==cb.get('case_fingerprint'),'cannot compare different cases')
    ea,eb=[read(p/'evidence.json') for p in (a,b)]
    for path,record,audit,items in [(a,ra,ca,ea),(b,rb,cb,eb)]:
        need(fingerprint(items)==audit['evidence_fingerprint'],'stale evidence')
        need(len(items)==len(record['pages'])==len(audit['edits']),'incomplete comparison')
        guards.check_delivery(path,{},items,audit,record)
    direct=cb['base_sha256']==ca['deck_sha256']; rows=[]; touched=[]; invisible=[]
    for edit,new in zip(cb['edits'],rb['pages']):
        j=edit['original_page'] if direct else new['page']; old=ra['pages'][j-1] if j and j<=len(ra['pages']) else None
        changed=not old or old['png_sha256']!=new['png_sha256']
        if changed: touched.append(new['page'])
        prev=ea[j-1] if old else {}; now=eb[new['page']-1]
        delta=[k for k in ('role','claim','claim_refs','seconds','notes','sources','uncertainty','layout','objects') if not delivery.identical(prev.get(k),now.get(k))]
        if delta and not changed: invisible.append(new['page'])
        rows.append(dict(page=new['page'],prior=j,changed_fields=delta,reason=edit['reason'],preview_changed=changed,text_changed=not old or norm(old['pdf_text'])!=norm(new['pdf_text']),review_unexpected_change=bool(direct and j==new['page'] and not edit['changes'] and changed),unmatched=new['unmatched_text_ids']))
    dump(output,dict(alignment='source slide' if direct else 'position only',same_engine=ra['engine']==rb['engine'],prior_count=len(ra['pages']),new_count=len(rb['pages']),changed_previews=touched,nonvisual_changes=invisible,omitted_source_pages=cb['omitted_pages'] if direct else None,pages=rows)); print('Changed previews:',touched,'Changes without visual differences:',invisible)

if __name__=='__main__':
    mode,*args=sys.argv[1:]
    if mode=='finalize': finalize(*args)
    elif mode=='seed': seed(*args)
    elif mode=='compare': compare(*args)
    elif mode=='brief': print(json.dumps(layout.brief(Deck(args[0])),ensure_ascii=False,separators=(',',':')))
    elif mode=='inspect':
        d=Deck(args[0]); print(json.dumps(dict(size_emu=d.wh,layouts=[d.describe(p) for p in d.layouts],slides=[d.describe(p) for p in d.slides],fonts=sorted({r.get('typeface') for k in d.raw if re.fullmatch('ppt/(theme|slideMasters|slideLayouts|slides)/[^/]+.xml',k) for r in d.get(k).iter() if r.get('typeface')})),ensure_ascii=False,indent=2))
    elif mode=='crop': crop(Path(args[0]).resolve(),int(args[1]),list(map(float,args[2:6])),args[6])
    elif mode=='extract': print(pdftext(Path(args[0]).resolve(),int(args[1]) if len(args)>1 else None))
    elif mode=='build': build(*args)
    elif mode=='render': render(*args)
    elif mode=='finish': finish(*args)
    elif mode=='publish': delivery.publish(*args)
    elif mode=='check': delivery.check(*args)
    else: raise SystemExit('brief | inspect | extract | crop | seed | build | render | compare | finish | finalize | publish | check — see SKILL.md')
