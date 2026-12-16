"""Lower short authoring instructions into inspectable, native PowerPoint operations."""
from oox import shapes, kind, info, text, q, one, ph, idx, lines, rect
from guards import require


def slots(deck, number):
    row=deck.describe(deck.layouts[number-1])
    valid=[]
    for item in row['shapes']:
        b=item['box']
        if item['slot'] is None or not b: continue
        x,y,w,h=b
        if min(x,y)>=0 and w>0 and h>0 and x+w<=1 and y+h<=1: valid.append(item)
    return valid


def brief(deck):
    layouts=[]
    for i in range(1,len(deck.layouts)+1):
        layouts.append([i,[[s['slot'],s['type'],s['box']] for s in slots(deck,i) if s['type'] not in ('dt','ftr','sldNum')]])
    pages=[]
    for i,path in enumerate(deck.slides,1):
        slide=deck.describe(path)
        pages.append([i,slide['layout'],[[s['id'],s['type'],s['text'][:85]] for s in slide['shapes']]])
    return dict(size_emu=deck.wh,layouts=layouts,pages=pages)


def clear(box, obstacles):
    """Stay inside the native slot. Trim away edge logos, footers and static text."""
    x,y,w,h=box
    for l,t,a,b in obstacles:
        if l>=x+w or t>=y+h or l+a<=x or t+b<=y: continue
        r,u=l+a+.009,t+b+.012
        pieces=[[x,y,l-x-.009,h],[x,y,w,t-y-.012],[r,y,x+w-r,h],[x,u,w,y+h-u]]
        x,y,w,h=max(pieces,key=lambda z:max(0,z[2])*max(0,z[3]))
        if w<=0 or h<=0: return None
    return [round(v,6) for v in (x,y,w,h)]


def candidates(deck,i):
    path=deck.layouts[i-1]; layout=deck.get(path)
    mp=deck.target(path,typ='slideMaster'); master=deck.get(mp)
    layers=[(path,layout)]
    if layout.get('showMasterSp') not in ('0','false'): layers.append((mp,master))
    obstacles=[]
    for layer,doc in layers:
        for s in shapes(doc):
            if ph(s) is not None:
                if kind(s) not in ('dt','ftr','hdr','sldNum'): continue
            elif not text(s).strip() and s.tag not in (q('p:pic'),q('p:graphicFrame'),q('p:grpSp')): continue
            b=deck.box(s,layer)
            if b and b[2]*b[3]<.85*deck.wh[0]*deck.wh[1]:
                obstacles.append([v/deck.wh[j%2] for j,v in enumerate(b)])
    pool=[]
    for item in slots(deck,i):
        k=item['type']
        if k not in ('title','ctrTitle','body','obj','pic','tbl'): continue
        matches=[s for s in shapes(layout) if idx(s)==item['slot']]
        if len(matches)!=1: continue
        shape=matches[0]; title=k in ('title','ctrTitle')
        parent=next((s for s in shapes(master) if kind(s)==('title' if title else 'body')),None)
        inherited=one(master,'p:txStyles/'+('p:titleStyle' if title else 'p:bodyStyle')+'/a:lvl1pPr/a:defRPr')
        pt=float(inherited.get('sz',0))/100 if inherited is not None else 0
        horizontal=True
        for obj in (parent,shape):
            if obj is None: continue
            run=one(obj,'p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr')
            if run is not None and run.get('sz'): pt=float(run.get('sz'))/100
            props=one(obj,'p:txBody/a:bodyPr'); tr=one(obj,'p:spPr/a:xfrm')
            if (ph(obj).get('orient')=='vert' or (props is not None and props.get('vert','horz')!='horz')
                    or any(t is not None and int(t.get('rot','0')) for t in (props,tr))): horizontal=False
        b=clear(item['box'],obstacles)
        if b and horizontal:
            pool.append(dict(item,box=b,override=b!=item['box'],pt=pt or (36 if title else 26)))
    return pool


def fitting(deck,slot,value,explicit=None,title=False):
    """Never rewrite the claim, alter the master or override a requested point size."""
    x,y,w,h=slot['box']
    width=w*deck.wh[0]/12700-(18 if title else 45)
    height=h*deck.wh[1]/12700-8
    size=slot['pt'] if explicit is None else explicit
    require(type(size) in (int,float) and 0<size<=400,'invalid point size')
    floor=size if explicit is not None else min(size,20 if title else 18)
    while True:
        needed=lines(value,width,size)*size*1.37+str(value).count('\n')*.24*size
        if needed<=height or size<=floor: return size,needed<=height
        size=max(floor,int(size)-1)


def choose(deck,given,pair,page=None,panels=None):
    page=page or {}; contents=panels or [{}]*(1+int(pair))
    opts=[]
    for i in ([given] if given is not None else range(1,len(deck.layouts)+1)):
        require(type(i) is int and 1<=i<=len(deck.layouts),'bad layout index')
        pool=candidates(deck,i)
        titles=[s for s in pool if s['type'] in ('title','ctrTitle')]
        if len(titles)!=1: continue
        title=titles[0]; x,y,w,h=title['box']
        body=[s for s in pool if s['type'] in ('body','obj','pic','tbl') and s['box'][1]>=y+h-.0001
              and s['box'][3]>=.23 and s['box'][2]>=.24]
        body.sort(key=lambda s:s['box'][0])
        split=pair and len(body)==1
        if split:
            # Only one text placeholder can inherit the original handle.
            s=body[0]; left,top,width,height=s['box']
            if s['type'] not in ('body','obj') or width<.61 or sum('text' in p for p in contents)>1: continue
            gap=.023
            share=(.5 if all('text' not in p for p in contents) else .44 if 'text' in contents[0] else .56)
            a=round((width-gap)*share,6); b=round(width-gap-a,6)
            body=[dict(s,box=[left,top,a,height],override=True),
                  dict(s,box=[round(left+a+gap,6),top,b,height],override=True)]
        if len(body)!=len(contents): continue
        if pair and body[0]['box'][0]+body[0]['box'][2]>body[1]['box'][0]+.00001: continue
        if not pair and body[0]['box'][2]<.45: continue
        if any((s['type']=='pic' and 'image' not in p) or (s['type']=='tbl' and not {'rows','csv'}&set(p))
               for s,p in zip(body,contents)): continue
        size,fits=fitting(deck,title,page.get('title',page.get('claim','')),page.get('title_pt'),True)
        area=sum(s['box'][2]*s['box'][3] for s in body)
        opts.append(((fits,not split,min(size,28),area),i,title,body))
    require(opts,'no safe horizontal title/content slots: inspect template and use explicit layout + ops')
    return max(opts,key=lambda z:z[0])[1:]


def place_caption(deck,x,op):
    """Use actual compact table height after CSV selection, not the slot height."""
    b=op.get('box')
    if not op.get('after_table'): return b
    previous=shapes(x)
    require(b and previous and one(previous[-1],'.//a:tbl') is not None,'expected table immediately before caption')
    _,top,_,height=rect(previous[-1])
    y=round((top+height)/deck.wh[1]+.014,6)
    require(y<=b[1]+.00001,'insufficient space between table and source')
    return [b[0],min(y,b[1]),b[2],b[3]]


def expand(deck,page):
    if 'panels' not in page:
        for op in page.get('ops',[]):
            if 'old' not in op or 'id' in op or 'slot' in op: continue
            n=page.get('from'); old=op['old']
            require(type(n) is int and 1<=n<=len(deck.slides) and old and 'cell' not in op,'provide source slide and unique text, or object id')
            hits=[s for s in shapes(deck.get(deck.slides[n-1])) if s.tag==q('p:sp') and old in text(s)]
            require(len(hits)==1,'ambiguous or missing original text: specify id')
            op['id']=int(info(hits[0]).get('id'))
        return
    require('from' not in page and not page.get('ops'),'panels are only for new slides without ops')
    panels=page.pop('panels'); require(isinstance(panels,list) and len(panels) in (1,2),'need one or two panels')
    panels=[dict(text=p) if isinstance(p,str) else dict(p) for p in panels]
    layout,head,slots_used=choose(deck,page.get('layout'),len(panels)==2,page,panels)
    page['layout']=layout
    def fit(op,slot,heading=False):
        limit=slot['pt']
        if not heading:
            limit=min(limit,max(18,int(title.get('pt',head['pt'])*.83)))
        pt,ok=fitting(deck,dict(slot,pt=limit),op['text'],op.get('pt'),heading)
        if pt!=slot['pt']: op['pt']=pt
        if not ok:
            msg='title: shorten visible title (preserve claim)' if heading else 'body: shorten or redistribute text'
            page.setdefault('layout_warnings',[]).append(msg+'; inspect wrap and clipping in export')
    title=dict(slot=head['slot'],text=page.get('title',page['claim']))
    if head['override']: title['box']=head['box']
    if 'title_pt' in page: title['pt']=page['title_pt']
    if 'claim_refs' in page: title['refs']=page['claim_refs']
    fit(title,head,True)
    ops=page['ops']=[title]
    for panel,s in zip(panels,slots_used):
        require(len(set(panel)&{'text','image','csv','rows'})==1 and set(panel)<=set('text image alt csv rows cols take delimiter pt refs caption caption_pt bold font color'.split()),'use one panel type; explicit geometry requires ops')
        cap=panel.pop('caption',''); cpt=panel.pop('caption_pt',None)
        tab='csv' in panel or 'rows' in panel
        x,y,w,h=s['box']
        if cap:
            width=w*deck.wh[0]/12700-16
            if cpt is None: cpt=12 if lines(cap,width,13)>lines(cap,width,12) else 13
            require(type(cpt) in (float,int) and 0<cpt<=400,'invalid caption point size')
            count=lines(cap,width,cpt)
            ch=round((count*1.45*cpt+9)*12700/deck.wh[1],6)
            require(ch<h*.4,'caption too large: shorten it and move detail to notes')
            base=round(y+h-ch,6)
            s=dict(s,box=[x,y,w,round(h-ch-.014,6)],override=True)
            caption=dict(name='Source',text=cap,box=[x,base,w,ch],pt=cpt,refs=panel.get('refs',list(range(len(page['refs'])))))
            if tab: caption['after_table']=True
            else: ops.append(caption)
        if 'text' in panel:
            panel['slot']=s['slot']; fit(panel,s)
        if 'text' not in panel or s['override']: panel['box']=s['box']
        if 'image' in panel: require(panel.get('alt'),'describe the image and its source panel')
        if tab: panel['compact']=True
        ops.append(panel)
        if tab and cap: ops.append(caption)
