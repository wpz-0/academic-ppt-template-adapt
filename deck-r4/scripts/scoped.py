"""Create scoped, guarded plan edits with stale-value protection."""
import copy,json,sys,hashlib
from pathlib import Path

def stamp(obj):
    return hashlib.sha256(json.dumps(obj,sort_keys=True,ensure_ascii=False).encode()).hexdigest()

def patch(plan,ops):
    p=copy.deepcopy(plan)
    slides={s['id']:s for s in p['slides']}
    if not ops or len(slides)!=len(p['slides']): raise ValueError('empty edit or duplicate slide ids')
    touched=set()
    for op in ops:
        sid,k=op['id'],op['field']
        if k in ('id','role','from_slides') or (sid,k) in touched:raise ValueError('protected or duplicate field')
        target=slides[sid]
        if k not in target or stamp(target[k])!=stamp(op['before']):raise ValueError('stale edit')
        if stamp(target[k])==stamp(op['after']):raise ValueError('unchanged')
        target[k]=op['after']
        touched.add((sid,k))
    p['edit_guard']={'parent':stamp(plan['slides']),'allowed':sorted(touched),'expected':stamp(p['slides'])}
    return p

def audit(plan,catalog,out,errors,flags):
    g=plan.get('edit_guard')
    if not g:return {'status':'initial'}
    if stamp(plan['slides'])!=g['expected']:errors.append('plan changed outside approved edit set')
    return g

def test(plan,catalog,out):
    s=plan['slides'][0]
    op=dict(id=s['id'],field='notes',before=s['notes'],after='Test cue')
    p=patch(plan,[op])
    assert plan['slides'][0]['notes']!=p['slides'][0]['notes']
    try:patch(p,[op])
    except ValueError:pass
    else:raise AssertionError
    p['slides'][1]['title']='drift'
    err=[]
    audit(p,catalog,out,err,[])
    assert err

if __name__=='__main__':
    load=lambda p:json.loads(Path(p).read_text(encoding='utf-8-sig'))
    new=patch(load(sys.argv[1]),load(sys.argv[2]))
    with Path(sys.argv[3]).open('x',encoding='utf8') as f:json.dump(new,f,ensure_ascii=False,indent=2)
