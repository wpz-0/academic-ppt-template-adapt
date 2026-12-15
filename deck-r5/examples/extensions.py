from pathlib import Path
import sys,json,importlib
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
out,work=map(Path,sys.argv[1:])
read=lambda p:json.loads(p.read_text(encoding='utf8'))
for name in ['scoped', 'objects']:
    importlib.import_module(name).test(read(out/'content_plan.json'),read(work/'catalog.json'),out)
    print('PASS',name)
