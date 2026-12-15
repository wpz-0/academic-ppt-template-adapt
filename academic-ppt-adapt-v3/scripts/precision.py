"""Check the editable workbook independently of chart XML caches."""
import io, re, unicodedata

def bound(label,source):
    def clean(x):
        return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(x))).casefold()
    key=clean(label)
    return bool(key and re.search(r'(?<![a-z])'+r'\s*'.join(map(re.escape,key))+r'(?![0-9a-z]|\.\d)',unicodedata.normalize('NFKC',source).casefold()))

def workbook(sl,ch,errors):
    try:
        import openpyxl
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        chart,=[s.chart for s in sl.shapes if s.has_chart]
        data=chart.part.part_related_by(RT.PACKAGE).blob
        book=openpyxl.load_workbook(io.BytesIO(data),read_only=True,data_only=True)
        try:
            rows=list(book.worksheets[0].values)
        finally:
            book.close()
        actual=[list(r) for r in rows[1:]]
        expected=[[str(c)]+[v[i] for v in ch['series'].values()] for i,c in enumerate(ch['categories'])]
        for r in actual: r[0]=str(r[0])
        if list(rows[0][1:])!=list(ch['series']) or actual!=expected:
            errors.append('embedded workbook differs from intended series')
        return rows
    except Exception as ex:
        errors.append('cannot verify embedded workbook '+str(ex))
        return []

def render_check(pg,ft,visible,warn):
    # Compare real word boxes instead of assuming a full placeholder is ink.
    words=sorted(pg.get_text('words'),key=lambda w:w[1])
    hits=[]
    for i,a in enumerate(words):
        r=ft.Rect(a[:4])
        for j in range(i+1,len(words)):
            b=words[j]
            if b[1]>=a[3]: break
            if a[5:7]==b[5:7]: continue
            t=ft.Rect(b[:4])
            inter=(r&t).get_area()
            if inter>0.38*min(r.get_area(),t.get_area()) and a[4]!=b[4]:
                hits.append([a[4],b[4],list(r),list(t)])
                if len(hits)>=12: break
        if len(hits)>=12: break
    if hits: warn.append('inspect rendered word collisions: '+str([v[:2] for v in hits[:3]]))
    return hits
