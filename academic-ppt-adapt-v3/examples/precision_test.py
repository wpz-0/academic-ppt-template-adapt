"""Additional negative controls. Run on the example only."""
import copy, io, sys, shutil, tempfile
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from review import review, C, Presentation, RT
from locate import resolve
from precision import bound
from openpyxl import load_workbook

base,work=map(Path,sys.argv[1:])
cat=C.load_json(work/'catalog.json')
plan=C.load_json(base/'content_plan.json')
assert bound('Fig. 1','Example p.3 Fig. 1')
for other in ('Fig. 10','Fig. 1a','Fig. 1.1'):
    assert not bound('Fig. 1',other)
print('Three ambiguous labels rejected')
p=copy.deepcopy(plan)
e=p['slides'][2]['evidence'][0]
e['lines']=[1,1]
q=e.pop('quote')
resolve(p,cat)
assert e['quote']==q
e['lines']=[1,900]
try: resolve(p,cat)
except ValueError: print('Line recovery and out-of-range rejection OK')
else: raise AssertionError('accepted missing lines')
with tempfile.TemporaryDirectory() as d:
    target=Path(d)/'out'
    shutil.copytree(base,target)
    path=target/'deck.pptx'
    deck=Presentation(path)
    chart,=[s.chart for s in deck.slides[3].shapes if s.has_chart]
    part=chart.part.part_related_by(RT.PACKAGE)
    book=load_workbook(io.BytesIO(part.blob))
    book.active['B2']=999
    buf=io.BytesIO()
    book.save(buf)
    part.blob=buf.getvalue()
    deck.save(path)
    errors=review(target,cat['template.pptx']['path'],plan,cat)['errors']
    assert any('workbook differs' in m for m in errors),errors
    assert not any('chart data or categories changed' in m for m in errors)
    print('Unchanged chart cache, altered workbook detected',errors)
