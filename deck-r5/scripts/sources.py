"""Index all inputs by file and physical page. No inference from a filename."""
from pathlib import Path
import argparse, hashlib, re, zipfile
from xml.etree import ElementTree as ET
import common as C


def digest(path):
    with open(path,'rb') as f:
        h=hashlib.sha256()
        for chunk in iter(lambda:f.read(1024*1024),b''):
            h.update(chunk)
        return h.hexdigest()


def shapes(group):
    for s in group:
        if hasattr(s,'shapes'):
            yield from shapes(s.shapes)
        else:
            yield s


def extract_slide(slide, dest=None):
    texts=[]; items=[]
    for s in shapes(slide.shapes):
        obj=dict(name=s.name,id=s.shape_id)
        if s.has_text_frame:
            obj['text']=s.text
            texts.append(s.text)
        if s.has_table:
            obj['rows']=[[c.text for c in r.cells] for r in s.table.rows]
            texts.extend(' | '.join(r) for r in obj['rows'])
        if s.has_chart:
            try:
                ch=s.chart
                obj['categories']=[str(c.label) for c in ch.plots[0].categories]
                texts.append(' | '.join(obj['categories']))
                obj['series']=[dict(name=v.name,values=list(v.values)) for v in ch.series]
                texts.extend(str(r) for r in obj['series'])
            except Exception as e:
                obj['chart_read_error']=str(e)
        if hasattr(s,'image') and dest:
            path=dest.parent/(dest.stem+'-'+str(s.shape_id)+'.'+s.image.ext)
            path.write_bytes(s.image.blob)
            obj['asset']=str(path)
            obj['crop_ltrb']=[s.crop_left,s.crop_top,s.crop_right,s.crop_bottom]
        items.append(obj)
    notes=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return '\n'.join(texts),items,notes.text if notes is not None else ''


def pages(path,dest):
    ext=path.suffix.lower()
    if ext=='.pdf':
        for p in C.pdf_pages_text(path):
            yield p,{}
    elif ext=='.pptx':
        from pptx import Presentation
        for i,sl in enumerate(Presentation(str(path)).slides,1):
            t,objects,notes=extract_slide(sl,dest/('s%03d'%i))
            yield t+'\n'+notes,dict(layout=sl.slide_layout.name,objects=objects,notes=notes)
    elif ext=='.docx':
        with zipfile.ZipFile(path) as z:
            root=ET.fromstring(z.read('word/document.xml'))
            yield '\n'.join(''.join(n.itertext()) for n in root.findall('.//{*}p')),{}
    elif ext in {'.md','.txt','.csv','.json','.tsv','.tex','.yaml','.yml'}:
        yield C.read_text(path),{}
    elif ext=='.xlsx':
        import openpyxl
        book=openpyxl.load_workbook(path,read_only=True,data_only=True)
        for sheet in book:
            yield '\n'.join(' | '.join('' if x is None else str(x) for x in row)
                            for row in sheet.values),dict(sheet=sheet.title)
        book.close()


def index(root,work):
    root=Path(root).resolve()
    catalog={}
    for i,p in enumerate(sorted(root.rglob('*'))):
        if not p.is_file() or p.is_symlink() or p.name.startswith('~$') or work.resolve() in p.parents:
            continue
        key=p.relative_to(root).as_posix()
        d=work/('src%03d'%i)
        d.mkdir(parents=True,exist_ok=True)
        record=catalog[key]=dict(path=str(p),sha256=digest(p),pages=[])
        try:
            with (d/'all.txt').open('w',encoding='utf8') as full:
                for j,(txt,extra) in enumerate(pages(p,d),1):
                    path=d/('page_%03d.txt'%j)
                    path.write_text(txt,encoding='utf8')
                    full.write('\n--- '+key+' #'+str(j)+' ---\n'+txt+'\n')
                    record['pages'].append(dict(page=j,text=str(path.resolve()),chars=len(txt.strip()),**extra))
            if p.suffix.lower()=='.pdf' and not record['pages']:
                record['error']='no text engine or no readable pages'
        except Exception as e:
            record['error']=str(e)
        empty=[x['page'] for x in record['pages'] if x['chars']<25]
        print(key,d,len(record['pages']),'pages; inspect visually',empty[:40],record.get('error',''))
        C.save_json(catalog,work/'catalog.json')


def crop(path,page,box,dest,dpi=240):
    ft=C._fitz()
    with ft.open(str(path)) as doc:
        if not 1<=page<=len(doc):
            raise ValueError('page out of range')
        pg=doc[page-1]
        clip=ft.Rect(*box) if box else pg.rect
        if not pg.rect.contains(clip) or clip.is_empty:
            raise ValueError('invalid crop; PDF points from top left')
        dest.parent.mkdir(parents=True,exist_ok=True)
        pg.get_pixmap(dpi=dpi,clip=clip).save(str(dest))
        C.save_json(dict(pdf_sha256=digest(path),page=page,box=list(clip),dpi=dpi,
                         image_sha256=digest(dest)),str(dest)+'.json')


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('input',type=Path)
    p.add_argument('out',type=Path)
    p.add_argument('--page',type=int)
    p.add_argument('--box',type=float,nargs=4)
    p.add_argument('--dpi',type=int,default=240)
    a=p.parse_args()
    if a.page is not None:
        crop(a.input,a.page,a.box,a.out,a.dpi)
    else:
        index(a.input,a.out)
