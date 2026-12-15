"""Diff real PowerPoint objects and their chart, picture, and notes content."""
from pptx import Presentation
from sources import extract_slide
from pathlib import Path
import hashlib,json

def snapshot(path):
    d=Presentation(str(path))
    pages=[]
    for s in d.slides:
        _,objs,notes=extract_slide(s)
        for o,shape in zip(objs,__import__('sources').shapes(s.shapes)):
            o['bounds']=[shape.left,shape.top,shape.width,shape.height]
            if hasattr(shape,'image'):
                o['sha256']=hashlib.sha256(shape.image.blob).hexdigest()
        pages.append(dict(layout=s.slide_layout.name,objects=objs,notes=notes))
    return pages

def audit(plan,catalog,out,errors,flags):
    pages=snapshot(out/'deck.pptx')
    snap=out/'object-history.json'
    previous=json.loads(snap.read_text(encoding='utf8')) if snap.exists() else {}
    old=previous.get('pages',{}) if previous.get('case_id')==plan.get('case_id') else {}
    current={}
    rows=[]
    for n,(s,page) in enumerate(zip(plan['slides'],pages),1):
        sid=s.get('id',str(n))
        current[sid]=page
        before=old.get(sid)
        if before is None:
            rows.append(dict(id=sid,added=True))
            continue
        def objs(x):return {str(o['id']):o for o in x['objects']}
        a,b=objs(before),objs(page)
        changed={k:sorted(f for f in set(a.get(k,{}))|set(b.get(k,{})) if a.get(k,{}).get(f)!=b.get(k,{}).get(f)) for k in set(a)|set(b) if a.get(k)!=b.get(k)}
        if changed or before!=page:
            rows.append(dict(id=sid,objects=changed,notes=before['notes']!=page['notes'],layout=before['layout']!=page['layout']))
    rows.extend(dict(id=k,removed=True) for k in old.keys()-current.keys())
    if old and plan.get('edit_guard'):
        allowed={x[0] for x in plan['edit_guard']['allowed']}
        for r in rows:
            if r['id'] not in allowed:errors.append('unexpected object change '+r['id'])
    snap.write_text(json.dumps(dict(case_id=plan.get('case_id'),pages=current),ensure_ascii=False),encoding='utf8')
    return rows

def test(plan,catalog,out):
    import tempfile,shutil
    with tempfile.TemporaryDirectory() as t:
        root=Path(t)
        path=root/'deck.pptx'
        shutil.copyfile(out/path.name,path)
        assert len(audit(plan,catalog,root,[],[]))==6
        assert not audit(plan,catalog,root,[],[])
        d=Presentation(str(path))
        d.slides[1].notes_slide.notes_text_frame.text='Unexpected'
        d.save(str(path))
        errors=[]
        rows=audit(dict(plan,edit_guard={'allowed':[['s01','notes']]}),catalog,root,errors,[])
        assert rows[0]['notes'] and errors
