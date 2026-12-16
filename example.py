"""Synthetic regression, NOT an official case. Run in a fresh work directory."""
from deck import *

def demo(template):
    template=Path(template).resolve(); d=Deck(template)
    layouts=[(i,int(idx(s))) for i,path in enumerate(d.layouts,1) for s in shapes(d.get(path)) if kind(s) in ('title','ctrTitle')]
    layout,slot=next(((i,j) for i,j in layouts if len([s for s in shapes(d.get(d.layouts[i-1])) if kind(s) in ('obj','body')])==1),layouts[0])
    rows='Batch,Time (ms)\nA,12.0\nB,15.0\n'; Path('demo.csv').write_text(rows,'utf8'); dump('case.json',dict(case_id='synthetic',output_contract={'required':['case_id','status','pages']}))
    ref=dict(file='demo.csv',locator='rows A and B, Time (ms)',quote=rows)
    def page(title,ops): return dict(layout=layout,claim=title,role='observation',seconds=20,refs=[ref],notes='Read the batch times. There is no estimate of variability.',ops=[dict(slot=slot,text=title,pt=24)]+ops)
    a=page('Batch A took 12.0 ms',[dict(csv='demo.csv',box=[.1,.32,.8,.42],pt=18)])
    b=page('Batch B took 15.0 ms',[dict(text='The table reports one time per batch.',box=[.1,.36,.8,.22],pt=18)])
    plan=dict(case_id='synthetic',count=2,seconds=40,audience='Example',base=str(template),pages=[a,b]); dump('draft.json',plan); build('case.json','draft.json','v1'); d=Deck('v1/presentation.pptx'); s=shapes(d.get(d.slides[1]))[0]; sid=int(info(s).get('id'))
    assert len(allx(d.get(d.slides[0]),'.//a:tc'))==6
    plan['base']='v1/presentation.pptx'
    for i,p in enumerate(plan['pages'],1):
        p['from']=i; p.pop('notes'); p.pop('layout'); p['ops']=[]
    b['reason']='Use a shorter label for the same measurement'; b['claim']='B took 15.0 ms'; b['ops']=[dict(id=sid,old='Batch B',text='B')]
    dump('edit.json',plan); build('case.json','edit.json','v2'); d2=Deck('v2/presentation.pptx')
    assert d.raw[d.slides[0]]==d2.raw[d2.slides[0]] and b['claim'] in text(d2.get(d2.slides[1]))
    assert all(d.describe(p)['notes']==d2.describe(p)['notes'] for p in d.slides)
    assert not read('v2/evidence.json')[1]['numbers_to_review']
    b['ops'][0]['text']='B 999'; dump('drift.json',plan); build('case.json','drift.json','drift'); assert '999' in read('drift/evidence.json')[1]['numbers_to_review']
    b['ops'][0]['old']='not-present'; dump('stale.json',plan)
    try: build('case.json','stale.json','stale')
    except ValueError as err: assert 'unique run' in str(err)
    else: raise AssertionError('stale update was not rejected')
    print('PASS synthetic only: native cells, slide isolation, notes, numeric drift, stale update')
if __name__=='__main__': demo(sys.argv[1])
