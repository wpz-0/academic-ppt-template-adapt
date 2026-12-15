"""Number raw lines once. Expand references without retyping scientific values."""
from pathlib import Path
import argparse, json
import common as C

def resolve(plan,cat):
    for s in plan['slides']:
        for e in s.get('evidence',[]):
            if 'lines' not in e: continue
            page=e['page']
            pages=cat[e['file']]['pages']
            if not 1<=page<=len(pages): raise ValueError(('page',e))
            raw=C.read_text(pages[page-1]['text']).splitlines()
            a,b=e['lines']
            if not 1<=a<=b<=len(raw): raise ValueError(('lines',e))
            q='\n'.join(raw[a-1:b]).strip()
            if not q or (e.get('quote') and e['quote']!=q): raise ValueError(('quote conflict',e))
            e['quote']=q
    return plan

if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('catalog')
    p.add_argument('key',nargs='?')
    p.add_argument('start',type=int,nargs='?',default=1)
    p.add_argument('end',type=int,nargs='?')
    p.add_argument('--plan')
    a=p.parse_args()
    cat=C.load_json(a.catalog)
    if a.plan:
        print(json.dumps(resolve(C.load_json(a.plan),cat),ensure_ascii=False,indent=2))
    elif not a.key:
        for k,v in cat.items():
            print(k,len(v['pages']),v.get('error',''),[x['page'] for x in v['pages'] if x['chars']<40])
    else:
        pages=cat[a.key]['pages']
        for page in pages[a.start-1:a.end]:
            print('---',a.key,page['page'])
            for i,t in enumerate(C.read_text(page['text']).splitlines(),1):
                print(i,t)
