"""Run after make_demo_inputs.py, pass the generated plan path."""
import sys,copy,tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from ledger import verify,record,load
p=load(sys.argv[1])
assert not verify(p)['errors'] and not verify(p)['warnings']
for experiment in ['swap','unit','label','table','duplicate']:
    q=copy.deepcopy(p)
    ch=q['slides'][3]['chart']
    if experiment=='swap':
        ch['series']['Latency']=[38,41,35]
        assert sorted(ch['series']['Latency'])==sorted(p['slides'][3]['chart']['series']['Latency'])
    elif experiment=='label':
        ch['categories']=['B','A','C']
    elif experiment=='unit':
        ch['unit']='s'
    elif experiment=='table':
        q['slides'][4]['table']['rows'][0][1]=35
    else:
        q['slides'][1]['id']=q['slides'][0]['id']
    errors=verify(q)['errors']
    assert errors,experiment
    print(experiment,errors[0])
with tempfile.TemporaryDirectory() as d:
    first=record(p,Path(d),{}, {})
    assert not record(p,Path(d),first,{})['diff']
    q=copy.deepcopy(p)
    q['slides'][2]['notes']+=' Review the labels.'
    diff=record(q,Path(d),first,{})['diff']
    assert len(diff)==1 and diff[0]['fields']==['notes'] and diff[0]['id']=='s03'
    print('single notes revision',diff[0]['id'])
