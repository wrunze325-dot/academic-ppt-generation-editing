"""Synthetic controls only. Run after example.py in the same isolated test folder."""
import copy
from pathlib import Path
import xml.etree.ElementTree as ET
from deck import build, finish, seed, read, dump, evidence, fingerprint
from oox import Deck, shapes, text, allx, one, q, xml, sha
import guards, delivery


def rejects(call, fragment):
    try:
        call()
    except ValueError as exc:
        if fragment not in str(exc):
            raise
        print('REJECT:', fragment)
    else:
        raise AssertionError('not rejected: '+fragment)


def run():
    assert not guards.exact_quote('12','-12.0')
    assert not guards.exact_quote('12','1 2')
    assert not guards.exact_quote('12','112 ms')
    assert guards.exact_quote('A took 12.0 ms','A took\n12.0 ms')
    case=read('case.json')
    case['output_contract']=['case_id','status','editable_source','export_artifact','content_map','compliance_checks','exceptions']
    dump('control-case.json',case)
    original=read('edit.json')
    # A and B values appear on the same page. Only one belongs to row A.
    ref=dict(file='demo.csv',locator='A, Time (ms)',cells=[dict(key='Batch',row='A',column='Time (ms)',value='12.0')])
    wrong=copy.deepcopy(ref); wrong['cells'][0]['value']='15.0'
    rejects(lambda:evidence(wrong,{}),'wrong value for A')
    assert evidence(ref,{})['verified_cells'][0]['record']==2
    cell=copy.deepcopy(ref); cell['cells'][0]['unit']='ms'
    unit_page=dict(claim='A: {{measure:0:0}}')
    guards.fill_values(unit_page,[evidence(cell,{})]);assert unit_page['claim']=='A: 12.0 ms'
    cell['cells'][0]['unit']='s'
    rejects(lambda:guards.fill_values(dict(claim='{{measure:0:0}}'),[evidence(cell,{})]),'exact unit')
    planned=copy.deepcopy(original); planned.update(preserve_order=True,locked_pages=[1])
    dump('control-order.json',dict(talk={'slides':2,'seconds':40}))
    planned['constraints']={k:{'file':'control-order.json','pointer':'/talk/'+v} for k,v in [('count','slides'),('seconds','seconds')]}
    wrong=copy.deepcopy(planned); wrong['pages'][0]['notes']='unauthorized replacement'; dump('bad-lock.json',wrong)
    rejects(lambda:build('control-case.json','bad-lock.json','bad-lock'),'locked page modified')
    wrong=copy.deepcopy(planned); wrong['seconds']=50; dump('bad-time.json',wrong)
    rejects(lambda:build('control-case.json','bad-time.json','bad-time'),'work order mismatch')
    wrong=copy.deepcopy(planned); wrong['pages'].reverse(); dump('bad-order.json',wrong)
    rejects(lambda:build('control-case.json','bad-order.json','bad-order'),'missing or reordered')
    # Split a title across two runs to simulate real PowerPoint direct formatting.
    d=Deck(planned['base']); part=d.slides[1]; x=d.get(part); shape=shapes(x)[0]
    para=one(shape,'p:txBody/a:p'); r=one(para,'a:r'); r2=copy.deepcopy(r)
    one(r,'a:t').text='Bat'; one(r2,'a:t').text='ch B took 15.0 ms'; one(r2,'a:rPr').set('b','1'); para.insert(list(para).index(r)+1,r2)
    d.put(part,x); d.save('split.pptx',list(d.ids)); planned['base']='split.pptx'
    page=planned['pages'][1]; page['refs']=[dict(file='demo.csv',locator='B, Time (ms)',cells=[dict(key='Batch',row='B',column='Time (ms)',value='15.0')])]
    page['claim']='B took {{cell:0:0}} ms'; page['claim_refs']=[0]; page['notes']='Batch B took {{cell:0:0}} ms. This is a single observation.'
    dump('control-plan.json',planned); build('control-case.json','control-plan.json','checked')
    implicit=copy.deepcopy(planned);implicit['pages'][1]['ops'][0].pop('id')
    dump('implicit.json',implicit);build('control-case.json','implicit.json','implicit')
    assert read('implicit/evidence.json')==read('checked/evidence.json')
    after=Deck('checked/presentation.pptx'); title=shapes(after.get(after.slides[1]))[0]
    assert text(title)=='B took 15.0 ms' and allx(title,'.//a:rPr')[1].get('b')=='1'
    assert after.raw[after.slides[0]]==d.raw[d.slides[0]]
    assert read('checked/evidence.json')[1]['claim']=='B took 15.0 ms'
    assert read('checked/changes.json')['verified_unchanged_pages']==[1]
    assert read('checked/plan.json')['pages'][1]['claim']==page['claim']
    clean=read('checked/result.json'); bad=dict(clean,editable_source='unrelated.pptx'); dump('bad-result.json',bad)
    rejects(lambda:finish('control-case.json','checked','bad-result.json'),'artifact path mismatch')
    for field,value in [('claim','not in the slide'),('seconds',99),('notes','different notes'),('sources',[])]:
        changed=copy.deepcopy(clean); changed['content_map'][0][field]=value
        dump('bad-result.json',changed)
        rejects(lambda:finish('control-case.json','checked','bad-result.json'),'differs from built evidence')
    spec=delivery.shape({'required':['case_id']})
    rejects(lambda:delivery.validate({},spec),'missing required')
    custom=copy.deepcopy(case)
    custom['output_contract']={'properties':{'content_map':{'type':'array','items':{'properties':{'slide_number':{'type':'integer'},'claim':{'type':'string'}},'required':['slide_number','claim']}}}}
    short=dict(clean,content_map=[dict(slide_number=row['page'],claim=row['claim']) for row in clean['content_map']])
    def check_short():
        delivery.reconcile(Path('checked'),short,read('checked/evidence.json'),read('checked/plan.json'),read('checked/changes.json'),None,custom['output_contract'])
    check_short(); short['content_map'][0]['slide_number']=2
    rejects(check_short,'slide_number mismatch')
    before=Path('demo.csv').read_bytes()
    try:
        Path('demo.csv').write_bytes(before+b'\n')
        rejects(lambda:finish('control-case.json','checked','checked/result.json'),'source changed or missing')
    finally:
        Path('demo.csv').write_bytes(before)
    finish('control-case.json','checked','checked/result.json')
    print('PASS: source, local edit, contract and preservation controls (synthetic only)')

if __name__=='__main__': run()
