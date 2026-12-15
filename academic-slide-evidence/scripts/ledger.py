"""Audit source-bound cells before rendering and compare successive page revisions."""
import json, re, sys, hashlib
from pathlib import Path
from decimal import Decimal

def load(p):
    return json.loads(Path(p).read_text(encoding='utf-8-sig'))

def fingerprint(obj):
    return hashlib.sha256(json.dumps(obj,sort_keys=True,ensure_ascii=False).encode()).hexdigest()

def verify(plan):
    if not __debug__:
        raise RuntimeError('Run Python without -O for binding validation')
    errors=[]; warnings=[]; rows=[]; seen=set()
    for n,s in enumerate(plan['slides'],1):
        sid=s.get('id') or 'page-'+str(n)
        if sid in seen:
            errors.append(f'p{n} duplicate id {sid}')
        seen.add(sid)
        cells={}
        chart=s.get('chart') or {}
        table=s.get('table') or {}
        for name,values in chart.get('series',{}).items():
            if len(values)!=len(chart['categories']):
                errors.append(f'p{n} category count mismatch')
            for i,(label,v) in enumerate(zip(chart['categories'],values)):
                cells[f'chart/{name}/{i}']=(label,v,chart.get('unit',''))
        for i,row in enumerate(table.get('rows',[])):
            for j,v in enumerate(row[1:],1):
                if isinstance(v,(int,float)) or re.fullmatch(r'[+-]?\d+(?:\.\d+)?',str(v)):
                    cells[f'table/{i}/{j}']=(row[0],v,table['header'][j])
        mapped=set()
        for b in s.get('bindings',[]):
            key=b.get('cell','')
            try:
                label,v,unit=cells[key]
                assert key not in mapped,'duplicate binding'
                idx=b['evidence']
                assert isinstance(idx,int) and idx>=0,'invalid evidence index'
                q=' '.join(s['evidence'][idx]['quote'].split()).replace('−','-')
                a,sep,z=b['pattern'].partition('{value}')
                assert sep and a.strip() and '{value}' not in z,'use one label before {value}'
                token=lambda x:r'(?<![A-Za-z0-9])'+re.escape(str(x))+r'(?![A-Za-z0-9])'
                assert str(label).strip() and re.search(token(label),a),'wrong group'
                matches=re.findall(r'(?<![A-Za-z0-9])'+re.escape(a)+r'([+-]?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?)(?!\w|\.\d)'+re.escape(z),q)
                assert len(matches)==1,'ambiguous or missing source value'
                assert Decimal(matches[0])==Decimal(str(v)),'value differs from source'
                u=b['unit']
                assert u and re.search(token(u),q) and re.search(token(u),str(unit)),'unit differs'
                mapped.add(key)
            except Exception as exc:
                errors.append(f'p{n} {key} binding: {exc}')
        if set(cells)-mapped:
            warnings.append(f'p{n} manually verify cells {sorted(set(cells)-mapped)}')
        rows.append(dict(id=sid,page=n,role=s.get('role'),seconds=s.get('seconds'),
                         claim=s.get('title'),bound=sorted(mapped),cells=cells,
                         sources=[(e.get('file'),e.get('page')) for e in s.get('evidence',[])],
                         fields={k:fingerprint(v) for k,v in s.items()}))
    return dict(errors=errors,warnings=warnings,pages=rows)

def record(plan,out,previous,catalog):
    r=verify(plan)
    for row in r['pages']:
        row['source_hashes']=[catalog.get(f,{}).get('sha256') for f,p in row['sources']]
        png=next((p for p in (out/'png').glob('slide-*.png') if p.stem[6:].isdigit() and int(p.stem[6:])==row['page']),None)
        row['render_sha256']=hashlib.sha256(png.read_bytes()).hexdigest() if png else None
    old={x['id']:x for x in previous.get('pages',[])}
    diff=[]
    for x in r['pages']:
        y=old.pop(x['id'],None)
        if not y:
            diff.append(dict(id=x['id'],added=x['page']))
            continue
        fields=sorted(k for k in x['fields'].keys()|y['fields'].keys() if x['fields'].get(k)!=y['fields'].get(k))
        pixels=(x['render_sha256']!=y['render_sha256']) if x['render_sha256'] and y['render_sha256'] else None
        sources=x['source_hashes']!=y['source_hashes']
        if fields or pixels or sources or x['page']!=y['page']:
            diff.append(dict(id=x['id'],before=y['page'],after=x['page'],fields=fields,render_changed=pixels,
                             source_changed=sources,old_claim=y['claim'],new_claim=x['claim']))
    diff.extend(dict(id=k,deleted=v['page']) for k,v in old.items())
    r.update(diff=diff,revision=fingerprint(r['pages']),parent=previous.get('revision'))
    (out/'ledger.json').write_text(json.dumps(r,ensure_ascii=False,indent=2),encoding='utf8')
    return r

if __name__=='__main__':
    r=verify(load(sys.argv[1]))
    print(json.dumps(r,ensure_ascii=False,indent=2))
    sys.exit(bool(r['errors']))
