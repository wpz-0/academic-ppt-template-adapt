"""Read the delivered files afresh. Exact, local evidence checks are diagnostic, never entailment."""
import argparse, hashlib, itertools, re, unicodedata
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as ET
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from PIL import Image, ImageDraw, ImageStat
import common as C
from precision import bound, workbook, render_check
from sources import extract_slide, digest, shapes


def norm(s):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(s)).replace('−','-').replace('\xad','')).lower()


def numbers(txt):
    t=unicodedata.normalize('NFKC',txt).replace('−','-')
    return set(re.findall(r'(?<![\d.])[+-]?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?%?',re.sub(r'\s+%','%',t)))


def sha(data):
    return hashlib.sha256(data).hexdigest()


def signature(layout):
    master=layout.slide_master
    theme=master.part.part_related_by(RT.THEME)
    def fingerprint(x):
        return sha(ET.tostring(ET.fromstring(x),method='c14n'))
    return dict(layout=str(layout.part.partname),master=str(master.part.partname),
                theme=str(theme.partname),layout_sha=fingerprint(layout.part.blob),
                master_sha=fingerprint(master.part.blob),theme_sha=fingerprint(theme.blob))


def contrast_samples(pg,spans,ft):
    """Estimate text contrast only on nearly uniform backgrounds."""
    from collections import Counter
    pix=pg.get_pixmap(colorspace=ft.csRGB,alpha=False)
    page=Image.frombytes("RGB",(pix.width,pix.height),pix.samples)
    samples=[]
    for span in spans:
        if len(span["text"].strip())<2:
            continue
        box=ft.Rect(span["bbox"]) & pg.rect
        if box.is_empty:
            continue
        area=page.crop(tuple(box.irect))
        size=area.width*area.height
        if not size:
            continue
        (bg,n),=Counter(area.getdata()).most_common(1)
        if n<size*.51:
            continue
        ink='%06X'%(span["color"] & 0xffffff)
        ratio=C.contrast(ink,'%02X%02X%02X'%bg)
        samples.append(dict(sample=span["text"][:40],size=round(span["size"],1),ratio=round(ratio,2)))
    return samples


def review(out,template,plan,catalog,font_policy='keep'):
    out=Path(out)
    deck=Presentation(str(out/'deck.pptx'))
    tpl=Presentation(str(template))
    layouts=[signature(l) for m in tpl.slide_masters for l in m.slide_layouts]
    issues=[]; alerts=[]; pages=[]; mapped=set()
    with ZipFile(out/'deck.pptx') as z:
        if z.testzip() or len(z.namelist())!=len(set(z.namelist())):
            issues.append('broken or duplicate ZIP entry')
    pdf=out/'deck.pdf'
    ft=C._fitz()
    doc=ft.open(str(pdf)) if pdf.exists() and ft else None
    pdftext=C.pdf_pages_text(pdf) if pdf.exists() and not ft else []
    preview=sorted((out/'png').glob('slide*.png'),key=lambda p:int(re.search(r'\d+',p.stem)[0]))
    contact=Image.new('RGB',(960,210*max(1,(len(preview)+2)//3)),'#e4e9ed')
    constraints=plan.get('constraints',{})
    count=constraints.get('slides',len(plan['slides']))
    if count!=len(deck.slides) or len(plan['slides'])!=count:
        issues.append('slide budget or plan count mismatch')
    seconds=sum(s.get('seconds',0) for s in plan['slides'])
    if constraints.get('seconds') and seconds!=constraints['seconds']:
        issues.append('speaker time allocations differ from budget')
    start=plan.get('starting_deck')
    old=catalog.get(start,{}) if start else {}
    if start and not old.get('pages'):
        issues.append('starting deck not indexed')
    def excerpt(e):
        p=e.get('page',1)
        rec=catalog.get(e.get('file'),{})
        if not isinstance(p,int) or not 1<=p<=len(rec.get('pages',[])):
            return '',None
        path=Path(rec['pages'][p-1]['text'])
        return (C.read_text(path) if path.is_file() else ''),rec.get('sha256')
    for i,sl in enumerate(deck.slides):
        j=i+1
        s=plan['slides'][i] if i<len(plan['slides']) else {}
        errs=[]; warn=[]
        layout=sl.slide_layout
        sig=signature(layout)
        candidates=[k for k,f in enumerate(layouts) if all(f[x]==sig[x] for x in
                    ('layout_sha','master_sha','layout','master'))]
        if not candidates:
            errs.append('master/layout chain differs from template')
        elif sig['theme_sha']!=layouts[candidates[0]]['theme_sha']:
            (errs if font_policy=='keep' else warn).append('theme changed; check font log')
        want=s.get('layout')
        if isinstance(want,int) and want not in candidates:
            errs.append('wrong requested layout index')
        if isinstance(want,str) and want.lower() not in layout.name.lower():
            warn.append('requested layout missing; verify fallback')
        slots={ph.placeholder_format.idx for ph in layout.placeholders}
        used=[ph.placeholder_format.idx for ph in sl.placeholders]
        if set(used)-slots:
            errs.append('unbound placeholder')
        if not used:
            warn.append('no live placeholder; check fallback')
        text,objects,notes=extract_slide(sl)
        if not s.get('notes') or norm(s['notes']) not in norm(notes):
            errs.append('speaker cue absent or changed')
        if norm(s.get('title','')) not in norm(text):
            warn.append('title split or lost; inspect')
        linked=[]; support=[]
        for e in s.get('evidence',[]):
            raw,h=excerpt(e)
            q=e.get('quote','')
            match=bool(q and norm(q) in norm(raw))
            detail=dict(e,sha256=h,quote_match=match)
            linked.append(detail)
            if not e.get('source') or not e.get('claim'):
                errs.append('incomplete evidence locator or claim')
            if e.get('source') and norm(e['source']) not in norm(notes):
                errs.append('source absent in notes')
            if match:
                support.append(q)
                offset=norm(raw).index(norm(q))
                detail['normalized_span']=[offset,offset+len(norm(q))]
                if norm(raw).count(norm(q))>1:
                    warn.append('repeated quote on page: '+e.get('source',''))
            elif q and h:
                hits=[v['page'] for v in catalog[e['file']]['pages'] if norm(q) in norm(C.read_text(v['text']))]
                errs.append('unmatched quote: '+str(e.get('source'))+' candidate pages '+str(hits[:8]))
            elif e.get('visual') and e.get('file') in catalog and e.get('page',1)>=1:
                if catalog[e['file']]['pages'] and not h:
                    errs.append('visual page outside document')
                warn.append('visual evidence requires inspection: '+e.get('source',''))
            else:
                errs.append('missing or unmatched quote: '+str(e.get('source')))
            if e.get('confidence')=='inferred':
                warn.append('inference: '+e.get('claim',''))
        if not linked:
            errs.append('no source binding')
        for k in ('chart','table'):
            obj=s.get(k) or {}
            if obj.get('fig_id') and not any(bound(obj['fig_id'],e.get('source','')) for e in linked):
                errs.append(k+' ID not bound to evidence')
        visible=[]; rects=[]; figs=[]; off=[]
        for obj in sl.shapes:
            if obj.name in ('adapt:page-number','adapt:footer'):
                continue
            if obj.has_text_frame and obj.text.strip():
                visible.extend(x.text for x in obj.text_frame.paragraphs if x.text.strip())
            elif obj.has_table:
                visible.extend(c.text for c in obj.table.iter_cells() if c.text.strip())
            elif obj.name.startswith('Figure:'):
                figs.append(obj)
            elif not obj.has_chart:
                continue
            if obj.width and obj.height:
                x,y,w,h=[float(v or 0)/12700 for v in (obj.left,obj.top,obj.width,obj.height)]
                rects.append((obj.name,x,y,x+w,y+h))
                if x<-.5 or y<-.5 or x+w>deck.slide_width/12700+.5 or y+h>deck.slide_height/12700+.5:
                    off.append(obj.name)
        for a,b in itertools.combinations(rects,2):
            dx=min(a[3],b[3])-max(a[1],b[1])
            dy=min(a[4],b[4])-max(a[2],b[2])
            if dx>3 and dy>3:
                warn.append('overlap %.1f x %.1f pt: %s / %s'%(dx,dy,a[0],b[0]))
        if off:
            errs.append('out of bounds '+str(off))
        media=s.get('figures') or ([s['figure']] if s.get('figure') else [])
        if len(media)!=len(figs):
            errs.append('missing or extra planned picture')
        assets=[]
        for f,pic in zip(media,figs):
            src=Path(f['path'])
            meta=C.load_json(str(src)+'.json',{})
            asset=dict(file=str(src),source_sha=digest(src) if src.is_file() else None,
                       embedded_sha=sha(pic.image.blob),crop=meta,fig_id=f.get('fig_id'))
            assets.append(asset)
            if src.suffix.lower() in ('.png','.jpg','.jpeg') and asset['source_sha']!=asset['embedded_sha']:
                errs.append('picture bytes differ from source')
            if meta.get('pdf_sha256') and (meta.get('image_sha256')!=asset['source_sha'] or
                  not any(e['sha256']==meta['pdf_sha256'] and e.get('page')==meta['page'] for e in linked)):
                errs.append('crop provenance mismatch')
            if not f.get('fig_id') or not bound(f['fig_id'],text):
                errs.append('missing figure ID')
            elif not any(bound(f['fig_id'],e.get('source','')) for e in linked):
                errs.append('figure ID not bound to evidence')
        cells=[]
        if s.get('chart'):
            actual=[x for x in objects if 'series' in x]
            ch=s['chart']
            cells=workbook(sl,ch,errs)
            if len(actual)!=1 or actual[0]['categories']!=list(map(str,ch['categories'])) or {
                    v['name']:v['values'] for v in actual[0]['series']}!=ch['series']:
                errs.append('chart data or categories changed')
            visible.extend(str(v) for vs in ch['series'].values() for v in vs)
        if s.get('table'):
            tab=s['table']
            if [x['rows'] for x in objects if 'rows' in x]!=[[list(map(str,r)) for r in [tab['header']]+tab['rows']]]:
                errs.append('table values changed')
        numeric_text='\n'.join(visible+[s.get('notes','')])
        for fig in media+[s.get("chart",{}),s.get("table",{})]:
            if fig.get("source"):
                numeric_text=numeric_text.replace(str(fig["source"]),"")
        pending=sorted(numbers(numeric_text)-numbers('\n'.join(support)))
        if pending:
            if not s.get('number_review') and not any(e.get('visual') for e in linked):
                errs.append("check non-verbatim numbers or supply number_review: "+str(pending))
            warn.append('numbers outside matched quotes (check IDs, signs, units and derivations): '+str(pending))
        migration=[]
        for k in s.get('from_slides',[]):
            if not isinstance(k,int) or not 1<=k<=len(old.get('pages',[])):
                errs.append('invalid starting page '+str(k))
                continue
            mapped.add(k)
            before=old['pages'][k-1]
            migration.append(dict(page=k,layout=before.get('layout'),before=C.read_text(before['text']),
                                  change=s.get('change'),after=text))
            if not s.get('change'):
                errs.append('missing migration reason')
        render={}
        if i<len(preview):
            with Image.open(preview[i]) as im:
                im=im.convert('RGB')
                if max(ImageStat.Stat(im).stddev)<1:
                    errs.append('nearly blank render')
                render['png']=preview[i].relative_to(out).as_posix()
                render['png_sha']=digest(preview[i])
                im.thumbnail((312,182))
                x,y=(i%3)*320+4,(i//3)*210+4
                contact.paste(im,(x,y))
                ImageDraw.Draw(contact).text((x,y+183),str(j),fill='black')
        else:
            errs.append('missing PNG')
        if doc is not None and i<len(doc):
            pg=doc[i]
            txt=pg.get_text()
            blocks=pg.get_text('dict',flags=0)['blocks']
            spans=[sp for b in blocks for line in b.get('lines',[]) for sp in line['spans'] if sp['text'].strip()]
            render.update(fonts=sorted(set(sp['font'] for sp in spans)),
                          min_size=min([round(sp['size'],1) for sp in spans] or [0]),
                          pictures=len(pg.get_image_info()),dimensions=list(pg.rect))
            samples=contrast_samples(pg,spans,ft)
            render['contrast_samples']=len(samples)
            render['low_contrast']=[v for v in samples if v['ratio']<(3 if v['size']>=18 else 4.5)]
            if render['low_contrast']:
                warn.append('inspect contrast: '+str(render['low_contrast'][:2]))
            if render['pictures']<len(figs):
                errs.append('possible missing figure in PDF')
            render['word_collisions']=render_check(pg,ft,visible,warn)
            for pic in figs:
                expected=ft.Rect(pic.left/deck.slide_width*pg.rect.width,pic.top/deck.slide_height*pg.rect.height,
                    (pic.left+pic.width)/deck.slide_width*pg.rect.width,(pic.top+pic.height)/deck.slide_height*pg.rect.height)
                if not any((expected & ft.Rect(v['bbox'])).get_area()>.90*expected.get_area()
                           for v in pg.get_image_info()):
                    warn.append('image position differs in PDF: '+pic.name)
            if '\ufffd' in txt or '\u25a1' in txt:
                warn.append('possible missing glyph in PDF')
            if render['min_size']<9:
                warn.append('very small rendered text')
        elif i<len(pdftext):
            txt=pdftext[i]
            warn.append('no PDF image or span inspection')
        else:
            txt=''
            errs.append('missing PDF page')
        render['unmatched']=[v for v in visible if len(norm(v))>=3 and norm(v) not in norm(txt)]
        if render['unmatched']:
            warn.append('verify PDF text differences: '+str(render['unmatched'])[:140])
        if norm(s.get('title','')) not in norm(txt):
            errs.append('title not found on corresponding PDF page')
        pages.append(dict(slide=j,claim=s.get('title'),evidence=linked,notes=notes,seconds=s.get('seconds'),
            workbook=cells,visible=text,unmatched_numbers=pending,chain=sig,layout_indices=candidates,placeholders=used,
            regions_pt=rects,migration=migration,assets=assets,render=render,errors=errs,review=warn))
        issues.extend('p%d %s'%(j,m) for m in errs)
        alerts.extend('p%d %s'%(j,m) for m in warn)
    if doc is not None:
        doc.close()
    if preview:
        contact.save(out/'overview.png')
    omitted=plan.get('omitted_slides',{})
    for n in range(1,len(old.get('pages',[]))+1):
        if n not in mapped and not omitted.get(str(n)):
            issues.append('unaccounted starting slide '+str(n))
    report=dict(errors=issues,review=alerts,slides=pages,seconds=seconds,omitted_slides=omitted,
                constraints=constraints,files={f.name:digest(f) for f in [pdf,out/'deck.pptx',Path(template)] if f.is_file()})
    C.save_json(report,out/'audit.json')
    lines=['# Slide review','']
    for row in pages:
        lines+=['## %d · %s'%(row['slide'],row['claim']),'',
                'Layout %s · Master %s · %s s'%(row['chain']['layout'],row['chain']['master'],row['seconds']),'',
                row['notes'],'']
        lines.extend('- %s → %s · %s'%(e.get('claim'),e.get('source'),e.get('quote',e.get('visual',''))) for e in row['evidence'])
        lines.extend('- Original %s → %s'%(m['page'],m.get('change')) for m in row['migration'])
        lines.extend('- Review · '+v for v in row['errors']+row['review'])
        lines+=['','![%d](%s)'%(row['slide'],row['render']['png']) if 'png' in row['render'] else 'Preview unavailable','']
    (out/'review.md').write_text('\n'.join(lines),encoding='utf8')
    return report


if __name__=='__main__':
    p=argparse.ArgumentParser()
    p.add_argument('out',type=Path)
    p.add_argument('template')
    p.add_argument('catalog')
    a=p.parse_args()
    r=review(a.out,a.template,C.load_json(a.out/'content_plan.json'),C.load_json(a.catalog))
    print(r['errors'],r['review'])
