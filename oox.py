"""Slide surgery on transitional PPTX, using only Python's standard library."""
import copy, hashlib, json, posixpath as pp, re, struct, unicodedata, zipfile
from pathlib import Path
from xml.etree import ElementTree as X

NS = dict(p='http://schemas.openxmlformats.org/presentationml/2006/main',
          a='http://schemas.openxmlformats.org/drawingml/2006/main',
          r='http://schemas.openxmlformats.org/officeDocument/2006/relationships',
          rel='http://schemas.openxmlformats.org/package/2006/relationships',
          ct='http://schemas.openxmlformats.org/package/2006/content-types')
for k,v in NS.items(): X.register_namespace(k,v)
def q(s):
    k,n=s.split(':'); return '{'+NS[k]+'}'+n
def el(s,**kw): return X.Element(q(s),{k:str(v) for k,v in kw.items()})
def add(parent,s,**kw):
    y=el(s,**kw); parent.append(y); return y
def one(x,path): return x.find(path,NS)
def allx(x,path): return x.findall(path,NS)
def sha(b): return hashlib.sha256(b).hexdigest()
def xml(x):
    data=X.tostring(x,encoding='utf-8',xml_declaration=True)
    for prefix in (b'ct',b'rel'):
        if b'<'+prefix+b':' in data:
            data=data.replace(b'xmlns:'+prefix+b'=',b'xmlns=').replace(b'<'+prefix+b':',b'<').replace(b'</'+prefix+b':',b'</')
    return data
def text(x): return '\n'.join(''.join(t.text or '' for t in allx(p,'.//a:t')) for p in allx(x,'.//a:p'))
def info(s): return one(s,'./*/p:cNvPr')
def tree(x): return one(x,'p:cSld/p:spTree')
def shapes(x): return [s for s in tree(x) if info(s) is not None]
def ph(s): return one(s,'./*/p:nvPr/p:ph')
def kind(s): return ph(s).get('type','obj') if ph(s) is not None else ''
def idx(s): return ph(s).get('idx','0') if ph(s) is not None else None
def rect(s):
    tr=one(s,'p:spPr/a:xfrm')
    if tr is None: tr=one(s,'p:grpSpPr/a:xfrm')
    if tr is None: tr=one(s,'p:xfrm')
    if tr is None or one(tr,'a:off') is None or one(tr,'a:ext') is None: return None
    return [int(one(tr,t).get(k)) for t,k in [('a:off','x'),('a:off','y'),('a:ext','cx'),('a:ext','cy')]]
def setrect(sp,b,frame=False):
    tr=add(sp,'p:xfrm' if frame else 'a:xfrm'); add(tr,'a:off',x=b[0],y=b[1]); add(tr,'a:ext',cx=b[2],cy=b[3])
def bare(tag):
    x=el('p:'+tag); t=add(add(x,'p:cSld'),'p:spTree'); n=add(t,'p:nvGrpSpPr'); add(n,'p:cNvPr',id=1,name=''); add(n,'p:cNvGrpSpPr'); add(n,'p:nvPr'); add(t,'p:grpSpPr'); return x
def newshape(x,name,tag='sp',slot=None):
    s=el('p:'+tag); t=tree(x); ext=one(t,'p:extLst'); t.insert(len(t)-(ext is not None),s)
    suffix=tag[0].upper()+tag[1:]+'Pr'; n=add(s,'p:nv'+suffix)
    sid=max([int(c.get('id')) for c in allx(x,'.//p:cNvPr')]+[1])+1
    add(n,'p:cNvPr',id=sid,name=name); add(n,'p:cNv'+suffix); nv=add(n,'p:nvPr')
    if slot is not None: nv.append(copy.deepcopy(slot))
    return s

def write_text(s,value,pt=None,bold=False,font=None,color=None,reset=False):
    tx=one(s,'p:txBody')
    if tx is None:
        tx=add(s,'p:txBody'); add(tx,'a:bodyPr',wrap='square'); add(tx,'a:lstStyle')
    old=allx(tx,'a:p')
    for p in old: tx.remove(p)
    for i,line in enumerate(str(value).split('\n')):
        prev=old[min(i,len(old)-1)] if old and not reset else None
        p=add(tx,'a:p'); rp=None
        if prev is not None:
            pp0=one(prev,'a:pPr'); rp=one(prev,'a:r/a:rPr')
            if pp0 is not None: p.append(copy.deepcopy(pp0))
        r=add(p,'a:r'); rp=copy.deepcopy(rp) if rp is not None else el('a:rPr'); r.append(rp)
        for h in list(rp):
            if 'hlink' in h.tag: rp.remove(h)
        if pt: rp.set('sz',str(round(100*pt)))
        if bold: rp.set('b','1')
        if color:
            for a in list(rp):
                if a.tag==q('a:ln'): continue
                if a.tag.split('}')[-1].endswith('Fill'): rp.remove(a)
            fill=el('a:solidFill'); rp.insert(0,fill); add(fill,'a:srgbClr',val=color)
        if font:
            for f in ('latin','ea','cs'):
                node=one(rp,'a:'+f)
                if node is None: node=add(rp,'a:'+f)
                node.set('typeface',font)
        add(r,'a:t').text=line

def size(b):
    if b.startswith(b'\x89PNG\r\n\x1a\n'): return 'png',*struct.unpack('>II',b[16:24])
    if b[:2]==b'\xff\xd8':
        i=2
        while i<len(b)-9:
            if b[i]!=255: break
            if b[i+1] in (192,193,194,195): return 'jpeg',*struct.unpack('>HH',b[i+5:i+9])[::-1]
            i+=2+int.from_bytes(b[i+2:i+4],'big')
    raise ValueError('Use a genuine PNG or JPEG')

def measure(s):
    """Estimated ems for layout decisions only; export and check actual glyphs."""
    return sum(0 if unicodedata.combining(c) else 1 if unicodedata.east_asian_width(c) in 'WF'
               else .32 if c in ' .,:;ilI|' else .8 if c in 'MW@%' else .57 for c in str(s))

def lines(value,width,pt):
    """Estimate wrapped lines; avoid cutting a Latin word just to fill a line."""
    limit=max(width/pt,1)
    count=0
    for para in str(value).split('\n'):
        count+=1; used=0
        for token in re.findall(r'[a-zA-Z0-9]+|.',para):
            w=measure(token)
            if used and used+w>limit:
                count+=1; used=0
            used+=w
            while used>limit: used-=limit; count+=1
    return count

def table(x,b,rows,pt,compact=False):
    if not rows or not rows[0] or not all(isinstance(r,(list,tuple)) and len(r)==len(rows[0]) for r in rows):
        raise ValueError('need a nonempty rectangular table')
    if type(pt) not in (int,float) or not 0<pt<=400: raise ValueError('invalid table point size')
    m,n=len(rows),len(rows[0])
    widths=[b[2]//n]*n
    heights=[b[3]//m]*m
    if compact:
        # Avoid making short numeric columns as wide as long interval labels.
        weights=[max(4,min(24,max(map(measure,col))))**.7 for col in zip(*rows)]
        widths=[round(b[2]*v/sum(weights)) for v in weights]
        if m*(pt+6)*12700>b[3] or min(widths)<(pt+14)*12700:
            raise ValueError('table too dense: select essential rows/cols or re-plan; retain units and uncertainty')
        required=[round((12+pt*1.45*max(lines(s,w/12700-16,pt) for w,s in zip(widths,row)))*12700) for row in rows]
        if sum(required)<b[3]:
            height=min(b[3],max(sum(required),round(m*3.35*pt*12700)))
            heights=[v+(height-sum(required))//m for v in required]
            b=[b[0],b[1],b[2],height]
    widths[-1]+=b[2]-sum(widths); heights[-1]+=b[3]-sum(heights)
    s=newshape(x,'Source table','graphicFrame'); setrect(s,b,True)
    data=add(add(s,'a:graphic'),'a:graphicData',uri=NS['a'].rsplit('/',1)[0]+'/table'); t=add(data,'a:tbl'); pr=add(t,'a:tblPr',firstRow=1,bandRow=1)
    add(pr,'a:tableStyleId').text='{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'
    grid=add(t,'a:tblGrid')
    for w in widths: add(grid,'a:gridCol',w=w)
    for i,row in enumerate(rows):
        tr=add(t,'a:tr',h=heights[i])
        for v in row:
            tc=add(tr,'a:tc'); tx=add(tc,'a:txBody'); add(tx,'a:bodyPr'); add(tx,'a:lstStyle'); r=add(add(tx,'a:p'),'a:r'); add(r,'a:rPr',sz=round(pt*100),b=int(i==0)); add(r,'a:t').text=str(v); add(tc,'a:tcPr',anchor='ctr')
    return s

PRES='ppt/presentation.xml'; CT='[Content_Types].xml'
def rp(path): return pp.join(pp.dirname(path),'_rels',pp.basename(path)+'.rels')
class Deck:
    def __init__(self,path):
        with zipfile.ZipFile(path) as z: self.raw={n:z.read(n) for n in z.namelist()}
        self.orig=dict(self.raw); self.pres=self.get(PRES); self.ct=self.get(CT)
        self.wh=[int(one(self.pres,'p:sldSz').get(k)) for k in ('cx','cy')]
        self.ids=one(self.pres,'p:sldIdLst'); self.slides=[]; self.layouts=[]
        if self.ids is None:
            self.ids=el('p:sldIdLst'); self.pres.insert(list(self.pres).index(one(self.pres,'p:sldSz')),self.ids)
        for a in self.ids: self.slides.append(self.target(PRES,a.get(q('r:id'))))
        for master in allx(self.pres,'p:sldMasterIdLst/p:sldMasterId'):
            path=self.target(PRES,master.get(q('r:id')))
            for l in allx(self.get(path),'p:sldLayoutIdLst/p:sldLayoutId'): self.layouts.append(self.target(path,l.get(q('r:id'))))
    def get(self,path): return X.fromstring(self.raw[path])
    def put(self,path,x):
        # Keep ignorable prefix bindings referenced as strings by Office extensions.
        old=self.raw.get(path,b''); data=xml(x); root=data.find(b'>',data.find(b'?>')+2)
        for k,v in re.findall(rb'xmlns:([\w.-]+)="([^"]+)"',old[:old.find(b'>',old.find(b'?>')+2)]):
            if b'xmlns:'+k+b'=' not in data[:root]:
                attr=b' xmlns:'+k+b'="'+v+b'"'; data=data[:root]+attr+data[root:]; root+=len(attr)
        self.raw[path]=data
    def rels(self,path): return self.get(rp(path)) if rp(path) in self.raw else el('rel:Relationships')
    def target(self,path,rid=None,typ=None):
        for r in self.rels(path):
            if (rid and r.get('Id')==rid) or (typ and r.get('Type').endswith('/'+typ)):
                return pp.normpath(pp.join(pp.dirname(path),r.get('Target'))).lstrip('/')
    def link(self,path,target,typ):
        rs=self.rels(path); ids=[r.get('Id') for r in rs]; i=1
        while 'rId'+str(i) in ids: i+=1
        rid='rId'+str(i); add(rs,'rel:Relationship',Id=rid,Type=NS['r']+'/'+typ,Target=pp.relpath(target,pp.dirname(path))); self.put(rp(path),rs); return rid
    def content(self,path,typ):
        for a in self.ct:
            if a.get('PartName')=='/'+path: a.set('ContentType',typ); return
        add(self.ct,'ct:Override',PartName='/'+path,ContentType=typ)
    def part(self,typ,x):
        i=1
        while f'ppt/{typ}s/{typ}{i}.xml' in self.raw: i+=1
        path=f'ppt/{typ}s/{typ}{i}.xml'; self.put(path,x); self.content(path,'application/vnd.openxmlformats-officedocument.presentationml.'+typ+'+xml'); return path
    def box(self,s,path):
        b=rect(s)
        if b or ph(s) is None: return b
        for t in ('slideLayout','slideMaster'):
            nxt=self.target(path,typ=t)
            if not nxt: continue
            path=nxt
            for y in shapes(self.get(path)):
                if t=='slideLayout': match=idx(s)==idx(y)
                else: match=kind(y)=={'ctrTitle':'title','obj':'body','subTitle':'body'}.get(kind(s),kind(s))
                if match:
                    if rect(y): return rect(y)
                    if t=='slideLayout': s=y; break
    def describe(self,path):
        x=self.get(path); l=self.target(path,typ='slideLayout'); note=self.target(path,typ='notesSlide'); out=[]
        for s in shapes(x):
            b=self.box(s,path); out.append(dict(id=int(info(s).get('id')),name=info(s).get('name'),slot=idx(s),type=kind(s) or s.tag.split('}')[-1],box=[round(v/self.wh[i%2],4) for i,v in enumerate(b)] if b else None,text=text(s)[:2000]))
        # Headers, dates and slide-number fields are not a speaker script.
        script='\n'.join(text(s) for s in shapes(self.get(note)) if kind(s)=='body') if note else None
        return dict(part=path,name=one(x,'p:cSld').get('name'),layout=self.layouts.index(l)+1 if l in self.layouts else None,shapes=out,notes=script)
    def create(self,l):
        layout=self.layouts[l-1]; x=bare('sld'); add(add(x,'p:clrMapOvr'),'a:masterClrMapping'); path=self.part('slide',x); self.link(path,layout,'slideLayout'); rid=self.link(PRES,path,'slide'); e=el('p:sldId',id=1+max([255]+[int(v.get('id')) for v in self.ids])); e.set(q('r:id'),rid); self.ids.append(e); return path,e
    def picture(self,x,path,b,blob,label):
        ext,w,h=size(blob); name='ppt/media/ev'+sha(blob)[:20]+'.'+ext; self.raw[name]=blob; self.content(name,'image/'+ext); rid=self.link(path,name,'image')
        r=min(b[2]/w,b[3]/h); W,H=round(w*r),round(h*r); s=newshape(x,label,'pic'); info(s).set('descr',label); fill=add(s,'p:blipFill'); add(fill,'a:blip').set(q('r:embed'),rid); add(add(fill,'a:stretch'),'a:fillRect'); sp=add(s,'p:spPr'); setrect(sp,[b[0]+(b[2]-W)//2,b[1]+(b[3]-H)//2,W,H]); add(add(sp,'a:prstGeom',prst='rect'),'a:avLst'); return s
    def notes(self,path,value):
        note=self.target(path,typ='notesSlide')
        if not note:
            master=self.target(PRES,typ='notesMaster')
            if not master:
                m=bare('notesMaster'); sm=self.target(PRES,typ='slideMaster'); theme=self.target(sm,typ='theme'); m.append(copy.deepcopy(one(self.get(sm),'p:clrMap')))
                for typ,i,b in [('sldImg',1,[685800,685800,5486400,3086100]),('body',2,[685800,4000500,5486400,4457700])]:
                    s=newshape(m,typ,slot=el('p:ph',type=typ,idx=i)); setrect(add(s,'p:spPr'),b)
                master=self.part('notesMaster',m); self.link(master,theme,'theme'); n=el('p:notesMasterIdLst'); self.pres.insert(1,n); add(n,'p:notesMasterId').set(q('r:id'),self.link(PRES,master,'notesMaster'))
            x=bare('notes'); add(newshape(x,'Slide',slot=el('p:ph',type='sldImg',idx=1)),'p:spPr'); note=self.part('notesSlide',x); self.link(note,master,'notesMaster'); self.link(note,path,'slide'); self.link(path,note,'notesSlide')
        x=self.get(note); body=next((s for s in shapes(x) if kind(s)=='body'),None)
        if body is None:
            body=newshape(x,'Notes',slot=el('p:ph',type='body',idx=2)); add(body,'p:spPr')
        write_text(body,value); self.put(note,x)
    def save(self,dst,order):
        self.ids[:]=order; self.content(PRES,'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'); self.put(PRES,self.pres); self.put(CT,self.ct)
        rels=self.rels(PRES); used={e.get(q('r:id')) for e in order}
        for r in list(rels):
            if r.get('Type').endswith('/slide') and r.get('Id') not in used: rels.remove(r)
        self.put(rp(PRES),rels)
        # Do not ship discarded demo slides or their private notes/media.
        live={CT,'_rels/.rels'}; todo=['']
        while todo:
            p=todo.pop(); rel=rp(p)
            if rel not in self.raw: continue
            live.add(rel)
            for r in self.rels(p):
                if r.get('TargetMode')=='External': continue
                a=pp.normpath(pp.join(pp.dirname(p),r.get('Target'))).lstrip('/')
                if a not in live and a in self.raw: live.add(a); todo.append(a)
        for c in list(self.ct):
            if c.get('PartName') and c.get('PartName')[1:] not in live: self.ct.remove(c)
        self.put(CT,self.ct)
        with zipfile.ZipFile(dst,'w',compression=zipfile.ZIP_DEFLATED) as z:
            for p in sorted(live): z.writestr(p,self.raw[p])


