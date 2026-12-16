"""Final scientific handoff: check declared structure and bind the report to actual slides."""
from pathlib import Path
import math, json, re, shutil, tempfile
from guards import require, digest
from oox import Deck, sha


def fields(spec):
    if isinstance(spec,list):
        entries={}
        for item in spec:
            if isinstance(item,str): entries[item]={}
            elif isinstance(item,dict):
                name=item.get('name') or item.get('field') or item.get('key')
                if name: entries[name]=item
        return entries
    return spec if isinstance(spec,dict) else {}


def shape(contract):
    if isinstance(contract,list): contract={'fields':contract}
    if not isinstance(contract,dict): return {}
    if 'fields' not in contract and 'required_fields' not in contract:
        if any(k in contract for k in ('properties','items','type','required')): return contract
        contract={'fields':contract}
    props=fields(contract.get('properties',contract.get('fields',contract.get('required_fields'))))
    required=contract.get('required')
    if not isinstance(required,(list,dict)): required=contract.get('required_fields')
    if required is None:
        required=[k for k,s in props.items() if not isinstance(s,dict) or (s.get('required') is not False and not s.get('optional'))]
    return dict(contract,type=contract.get('type','object'),properties=props,required=list(fields(required)))


def validate(value,spec,at='result'):
    if isinstance(spec,str): spec={'type':spec}
    if not isinstance(spec,dict): return
    if 'fields' in spec or 'required_fields' in spec: spec=shape(spec)
    types=spec.get('type',[])
    if isinstance(types,str): types=[types]
    matches={'object':isinstance(value,dict),'array':isinstance(value,list),'string':isinstance(value,str),
             'integer':type(value) is int,'number':type(value) in (int,float),'boolean':type(value) is bool,'null':value is None}
    known=[t for t in types if t in matches] if isinstance(types,list) else []
    if value is None and spec.get('nullable'): return
    require(not known or any(matches[t] for t in known),f'{at}: expected {known}')
    if 'enum' in spec: require(any(identical(value,v) for v in spec['enum']),f'{at}: enum mismatch')
    if 'const' in spec: require(identical(value,spec['const']),f'{at}: const mismatch')
    if isinstance(value,dict):
        props=fields(spec.get('properties',{})); required=spec.get('required',[])
        if isinstance(required,list):
            missing=[k for k in required if isinstance(k,str) and k not in value]
            require(not missing,f'{at}: missing required contract fields {missing}')
        for key,v in value.items():
            if key in props: validate(v,props[key],at+'.'+key)
            elif spec.get('additionalProperties') is False: raise ValueError(at+': extra field '+key)
            elif isinstance(spec.get('additionalProperties'),dict): validate(v,spec['additionalProperties'],at+'.'+key)
    elif isinstance(value,list):
        require(spec.get('minItems',0)<=len(value)<=spec.get('maxItems',math.inf),at+': item count')
        for i,v in enumerate(value): validate(v,spec.get('items',{}),f'{at}[{i}]')
    elif isinstance(value,str):
        require(spec.get('minLength',0)<=len(value)<=spec.get('maxLength',math.inf),at+': length')
    elif type(value) in (float,int):
        require(math.isfinite(value) and spec.get('minimum',-math.inf)<=value<=spec.get('maximum',math.inf),at+': range')


def identical(a,b):
    return json.dumps(a,sort_keys=True,ensure_ascii=False,allow_nan=False)==json.dumps(b,sort_keys=True,ensure_ascii=False,allow_nan=False)


def reconcile(out,result,pages,plan,audit,rendered,contract):
    schema=shape(contract); validate(result,schema)
    complete=str(result.get('status','')).strip().lower() in {'success','ok','complete','completed','done','passed','succeeded'}
    require('status' not in result or (isinstance(result['status'],str) and result['status'].strip()),'empty status')
    require(len(pages)==len(plan['pages'])==len(audit['edits'])==plan['count'],'slide inventory changed')
    ppt=Deck(out/'presentation.pptx'); require(len(ppt.slides)==len(pages),'PPTX slide count mismatch')
    seconds=sum(p['seconds'] for p in pages);require(seconds<=plan['seconds'],'time budget exceeded')
    for i,(part,p,src,edit) in enumerate(zip(ppt.slides,pages,plan['pages'],audit['edits']),1):
        actual=ppt.describe(part)
        require(i==p['page']==edit['page'] and p['seconds']==src['seconds'],f'p{i}: order/time mismatch')
        require(sha(ppt.raw[part])==edit['new_sha256'],f'p{i}: unexpected slide XML')
        for field,key in [('objects','shapes'),('layout','layout'),('notes','notes')]:
            require(identical(p[field],actual[key]),f'p{i}: PPTX {field} mismatch')
    flags=list(audit['warnings'])
    if 'content_map' in result:
        declared=fields(schema.get('properties')).get('content_map',{})
        if not _page_map(result['content_map'],pages,declared):
            flags.append('Custom non-page mapping: compare manually against evidence.json; only structure checked')
    for key,name in [('editable_source','presentation.pptx'),('export_artifact','presentation.pdf')]:
        ref=result.get(key)
        if not ref: continue
        loc=ref if isinstance(ref,dict) else {'path':ref}
        refs=[loc[k] for k in ('path','file') if k in loc and loc[k] is not None]
        if refs or 'sha256' in loc or 'size_bytes' in loc:
            require(key!='export_artifact' or rendered is not None,'no verified export for '+key)
            require(refs and all(path in (name,'./'+name,'/app/output/'+name) for path in refs),
                    'use portable artifact paths: '+key)
            if 'sha256' in loc: require(loc['sha256']==digest(out/name),'wrong artifact sha256: '+key)
            if 'size_bytes' in loc: require(identical(loc['size_bytes'],(out/name).stat().st_size),'wrong artifact size: '+key)
    if str(result.get('status','')).lower().strip()=='partial' and 'exceptions' in result:
        require(result['exceptions'],'partial: state what is missing or unchecked')
    checks=result.get('compliance_checks')
    if isinstance(checks,dict):
        expected=dict(slide_count=len(pages),time_seconds=seconds,budget_seconds=plan['seconds'],rendered=rendered is not None,
                      protected_parts_equal=audit['protected_parts_equal'],unchanged_pages=audit['verified_unchanged_pages'],work_order_checks=audit['work_order_checks'])
        expected.update(rendered_pages=len(rendered['pages']) if rendered else 0, unmatched_text=[r['unmatched_text_ids'] for r in rendered['pages']] if rendered else [])
        for k in expected.keys() & checks.keys():require(identical(checks[k],expected[k]),'false compliance check: '+k)
    if complete:
        require(rendered is not None,'no verified export')
        _render_review(out,checks,rendered)
        for key in ('editable_source','export_artifact'):
            if key in result: require(isinstance(result[key],(str,dict)),'invalid artifact reference: '+key)
        require(all(p['claim'].strip() and (p['notes'] or '').strip() for p in pages),'claim or notes missing; mark partial')
        if 'compliance_checks' in result: require(checks,'missing compliance checks')
        if 'exceptions' in result: require(result['exceptions'] is not None,'exceptions not recorded')
    return {'case_id':result['case_id'],'slides':len(pages),'seconds':seconds,'budget':plan['seconds'],
            'source_digest':digest(out/'presentation.pptx'),'pdf_digest':digest(out/'presentation.pdf') if rendered else None,
            'rendered_pages':len(rendered['pages']) if rendered else 0,'status':result.get('status'),
            'review_flags':flags,'validation':'structural only; not an independent scientific review'}


def _page_map(mapping,pages,declared):
    """Compare actual page rows. Do not force section-level contracts into a page schema."""
    spec=shape(declared)
    paginated=isinstance(mapping,dict) and 'pages' in mapping
    if paginated:
        mapping=mapping['pages']
        spec=shape(fields(spec.get('properties')).get('pages',{}))
    if isinstance(mapping,str) and mapping in ('evidence.json','./evidence.json','/app/output/evidence.json'):
        return True
    aliases={'slide':'page','slide_number':'page','page_number':'page','duration_seconds':'seconds','speaker_notes':'notes'}
    page_keys={'page','slide','slide_number','page_number'}
    item=shape(spec.get('additionalProperties',{}) if isinstance(mapping,dict) else spec.get('items',{}))
    columns=fields(item.get('properties'))
    if isinstance(mapping,dict) and any(k.isdigit() for k in mapping):
        require(set(mapping)=={str(i) for i in range(1,len(pages)+1)},'missing or extra page keys')
        require(all(isinstance(row,dict) for row in mapping.values()),'expected page objects')
        mapping=[{'page':i,**mapping[str(i)]} for i in range(1,len(pages)+1)]
    elif not paginated and isinstance(mapping,dict) and (spec.get('properties') or spec.get('additionalProperties')):
        require(mapping,'empty content_map')
        return False
    elif not paginated and isinstance(mapping,list) and (columns or item.get('type') in ('string','number','integer')):
        if not page_keys.intersection(columns) and not any(isinstance(r,dict) and page_keys.intersection(r) for r in mapping):
            require(mapping,'empty content_map')
            return False
    require(isinstance(mapping,list) and len(mapping)==len(pages),'missing page mapping')
    for i,(actual,source) in enumerate(zip(mapping,pages),1):
        require(isinstance(actual,dict),f'p{i}: expected object')
        keys={'page','claim','seconds','sources','notes'}
        if columns: keys.intersection_update(item.get('required') or [])
        row=dict(actual)
        for alias,key in aliases.items():
            if alias in actual:
                require(identical(actual[alias],source[key]),f'p{i}: {alias} mismatch')
                row.setdefault(key,actual[alias])
        require(keys.issubset(row),f'p{i}: incomplete map, use built evidence.json')
        for key in row.keys() & source.keys():
            require(identical(row[key],source[key]),f'p{i}: result {key} differs from built evidence')
    return True


def _render_review(out,checks,ren):
    """External exports or unmatched text need a specific comparison, never a global boolean."""
    review=checks.get('render_review') if isinstance(checks,dict) else None
    sidecar=out/'render-review.json'
    if sidecar.exists():
        require(review is None and not sidecar.is_symlink(),'use only one regular render review')
        review=json.loads(sidecar.read_text('utf-8-sig'))
    expected=[(p['page'],p['unmatched_text_ids']) for p in ren['pages'] if p['unmatched_text_ids']]
    external=ren.get('provenance','').startswith('external')
    if not expected and not external and review is None: return
    require(isinstance(review,dict),'compare the rendered pages and record render_review, or retain partial')
    if external:
        require(isinstance(review.get('external'),str) and review['external'].strip(),'explain external PDF provenance in render_review.external')
    rows=review.get('pages',[])
    require(isinstance(rows,list) and len(rows)==len(expected),'render_review.pages must cover mismatches exactly')
    for row,(page,ids) in zip(rows,expected):
        require(isinstance(row,dict) and identical([row.get('page'),row.get('ids')],[page,ids])
                and isinstance(row.get('reason'),str) and row['reason'].strip(),
                f'p{page}: render_review needs exact ids and reason for visual match; otherwise keep partial')


_BASE={'presentation.pptx','plan.json','changes.json','evidence.json','talk.md','result.json'}
_EXPORT={'presentation.pdf','render.json'}
_MARK='verification.json'


def _owned(out):
    names=_BASE | _EXPORT | {_MARK,'render-review.json'}
    return {p.name for p in out.iterdir() if p.name in names or re.fullmatch(r'page-[0-9]+\.png',p.name)}


def inventory(out,ren):
    """Fixed portable basenames only. Do not take file paths from a manifest."""
    out=Path(out)
    names=set(_BASE)
    if ren is not None:
        names.update(_EXPORT)
        names.update(f'page-{i:02}.png' for i in range(1,len(ren['pages'])+1))
        if (out/'render-review.json').exists(): names.add('render-review.json')
    require(_owned(out)-{_MARK}==names,'missing, mixed or stale deliverables; use a fresh revision')
    for name in names:
        require((out/name).is_file() and not (out/name).is_symlink(),'expected regular file: '+name)
    return {name:digest(out/name) for name in sorted(names)}


def _manifest(out,case):
    from deck import read
    require(_MARK in _owned(out),'unverified or unowned output: use finish first or choose an empty destination')
    for name in _owned(out):
        require((out/name).is_file() and not (out/name).is_symlink(),'not a regular file: '+name)
    report=read(out/_MARK)
    require(identical(report.get('case_id'),case['case_id']),'foreign output case')
    ren=read(out/'render.json') if (out/'render.json').exists() else None
    files=inventory(out,ren)
    require(report.get('files')==files,'expired verification: files changed, rebuild or review again')
    return report,ren


def check(casefile,out):
    """Read-only recheck, including current upstream inputs, not just declared paths."""
    from deck import read
    return _verify(read(casefile),Path(out),True)


def _verify(case,out,current):
    from deck import read, fingerprint, script
    from guards import check_delivery, check_inputs
    report,ren=_manifest(out,case)
    audit,plan,pages,result=[read(out/k) for k in ('changes.json','plan.json','evidence.json','result.json')]
    require(all(identical(v['case_id'],case['case_id']) for v in (audit,plan,result)),'case_id mismatch')
    for k,val in [('case',case),('plan',plan),('evidence',pages)]:
        require(audit[k+'_fingerprint']==fingerprint(val),'stale '+k)
    require(audit['deck_sha256']==report['files']['presentation.pptx'],'stale PPTX')
    require((out/'talk.md').read_text('utf8')==script(pages,audit),'stale talk.md')
    if current: check_inputs(audit['input_hashes'])
    check_delivery(out,result,pages,audit,ren)
    actual=reconcile(out,result,pages,plan,audit,ren,case['output_contract'])
    actual.update(files=report['files'],talk_sha256=report['files']['talk.md'],result_sha256=report['files']['result.json'])
    require(identical(actual,report),'stale verification.json')
    if current: print('Checked',out,report['status'],report['slides'],'slides;',report['rendered_pages'],'rendered.')
    return report


def publish(casefile,source,destination='/app/output',mode='reviewed'):
    """Promote exactly one checked revision; preserve unrelated files on mounted output volumes."""
    from deck import read, finish
    require(mode in ('reviewed','draft','replace-partial'),'publish CASE REVISION OUTPUT [draft|replace-partial]')
    src=Path(source).resolve(); out=Path(destination)
    require(not out.is_symlink(),'destination must be a real directory')
    out=out.resolve()
    require(src!=out and src not in out.parents and out not in src.parents,'separate work and output directories')
    case=read(casefile)
    out.mkdir(exist_ok=True,parents=True)
    old=_owned(out)
    if old:
        require(mode!='draft','early draft must not replace previous deliverables')
        prior=_verify(case,out,False)
    if mode=='draft':
        require(_MARK not in _owned(src) and read(src/'result.json').get('status')=='partial','draft is for unverified partial only')
        names=inventory(src,None)
    else:
        report,_=_manifest(src,case)
        names=dict(report['files'])
        names[_MARK]=digest(src/_MARK)
    with tempfile.TemporaryDirectory(prefix='.promotion-',dir=out) as tmp:
        stage=Path(tmp); backup=stage/'previous'; backup.mkdir()
        for name,expected in names.items():
            shutil.copyfile(src/name,stage/name)
            require(digest(stage/name)==expected,'changed during copy: '+name)
        if mode=='draft': finish(casefile,stage,stage/'result.json')
        incoming=check(casefile,stage)
        downgrade=bool(old and prior['rendered_pages'] and not incoming['rendered_pages'])
        if mode=='replace-partial':
            result=read(stage/'result.json')
            require(downgrade and incoming['status']=='partial' and result.get('exceptions'),
                    'explicit withdrawal requires a reviewed unrendered partial and stated limits')
        else:
            require(not downgrade,'previous rendered output retained; fix export before replacing it')
        # Hold back result.json until every referenced file is in place. No directory swap:
        # /app/output can be a mount point. Roll back on a caught I/O or validation failure.
        require(old==_owned(out),'destination changed while staging')
        if old: require(_manifest(out,case)[0]==prior,'destination manifest changed while staging')
        moved=[]; installed=[]
        try:
            for name in sorted(old,key=lambda n:n!='result.json'):
                (out/name).replace(backup/name); moved.append(name)
            for name in sorted(_owned(stage),key=lambda n:n=='result.json'):
                (stage/name).replace(out/name); installed.append(name)
            return check(casefile,out)
        except BaseException:
            for name in reversed(installed): (out/name).replace(stage/name)
            for name in reversed(moved): (backup/name).replace(out/name)
            raise
