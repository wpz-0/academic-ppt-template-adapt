# -*- coding: utf-8 -*-
"""Create DEMO inputs for academic-ppt-adapt (a template with a real master/layouts, two
starting slides, two figures and a content plan). Everything here is an EXAMPLE, not a
benchmark case.

    python make_demo_inputs.py --out demo_inputs
    python ../scripts/build_deck.py --template demo_inputs/template.pptx \
        --plan demo_inputs/content_plan.json --out demo_output
"""
import argparse
import json
import re
import shutil
import zipfile
from pathlib import Path

APPT = None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="demo_inputs")
    a = ap.parse_args()
    out = Path(a.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Inches, Pt
    except ImportError:
        raise SystemExit("python-pptx is required: python -m pip install python-pptx")

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    master = prs.slide_masters[0]
    for ph in master.placeholders:
        if ph.placeholder_format.idx == 0:            # title band used by every layout
            ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(0.35), Inches(11.9), Inches(0.9)
    helper = prs.slides.add_slide(prs.slide_layouts[6])  # scratch slide: masters cannot add shapes
    bar = helper.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.16))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0x1F, 0x6F, 0x78)
    bar.line.fill.background()
    master.shapes._spTree.append(bar._element)          # move it onto the master
    lst = prs.slides._sldIdLst                           # drop the scratch slide
    prs.part.drop_rel(lst[0].rId)
    lst.remove(lst[0])
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            if ph.placeholder_format.idx == 0:
                ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(0.45), Inches(11.9), Inches(0.8)
            elif ph.placeholder_format.idx in (1, 10, 11):
                ph.left, ph.top, ph.width = Inches(0.7), Inches(1.45), Inches(11.9)
                ph.height = Inches(5.3)
    for ph in prs.slide_layouts[0].placeholders:
        if ph.placeholder_format.idx==0:
            ph.top=Inches(2.5)
        if ph.placeholder_format.idx==1:
            ph.top,ph.height=Inches(3.6),Inches(1.3)
    # starting slide 0: the sample cover the plan clones
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "Demo Lab Report Title"
    s0.placeholders[1].text = "Presenter   2026"
    # starting slide 1: a styled results slide (accent rule under the title)
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Sample result slide"
    s1.placeholders[1].text = "Replace me"
    rule = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.3), Inches(2.2), Pt(4))
    rule.fill.solid()
    rule.fill.fore_color.rgb = RGBColor(0xE8, 0xA3, 0x3D)
    rule.line.fill.background()
    raw = out / "_raw.pptx"
    prs.save(str(raw))
    # theme: accent + East-Asian theme font
    with zipfile.ZipFile(str(raw)) as zin, zipfile.ZipFile(str(out / "template.pptx"), "w",
                                                           zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/theme/theme"):
                txt = data.decode("utf-8")
                txt = txt.replace('<a:srgbClr val="4472C4"/>', '<a:srgbClr val="1F6F78"/>')
                txt = txt.replace('<a:ea typeface=""/>', '<a:ea typeface="Microsoft YaHei"/>')
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    raw.unlink()

    # EXAMPLE ONLY. The panel is a render of known synthetic data.
    import fitz
    from PIL import Image,ImageDraw
    im=Image.new('RGB',(1100,600),'white')
    draw=ImageDraw.Draw(im)
    for k,v in enumerate([41,38,35]):
        x=130+k*320
        draw.rectangle((x,500-10*v,x+170,500),fill='#176469')
        draw.text((x+60,440-10*v),str(v),font_size=40,fill='#111111')
        draw.text((x+70,515),'ABC'[k],font_size=42,fill='#111111')
    draw.line((50,500,1050,500),fill='black',width=3)
    im.save(out/'panel.png')
    doc=fitz.open()
    lines=['Example only. Screening three settings for lower latency.',
           'Method. One run per setting on the same simulated workload.',
           'Fig. 1. Latency (ms): A 41, B 38, C 35.',
           'Table 1. C 35 ms versus A 41 ms; difference 6 ms.',
           'No repeated runs. These observations cannot establish stability.']
    for k,t in enumerate(lines):
        pg=doc.new_page()
        pg.insert_text((40,60),t,fontsize=12)
        if k==2:
            pg.insert_image(fitz.Rect(40,100,535,370),filename=str(out/'panel.png'))
    doc.save(out/'source.pdf')
    doc.close()
    start=Presentation()
    for text in ('Scope','Timing','Limits'):
        sl=start.slides.add_slide(start.slide_layouts[1])
        sl.shapes.title.text=text
        sl.placeholders[1].text={'Scope':lines[0],'Timing':lines[2],'Limits':lines[4]}[text]
    start.save(out/'start.pptx')
    case=dict(case_id='example-only',output_contract={'required':['case_id','status','presentation','slide_map','verification']})
    (out/'case.json').write_text(json.dumps(case),encoding='utf8')
    def slide(role,title,cue,pg,old,reason,**kw):
        return dict(role=role,title=title,notes=cue,seconds=30,from_slides=[old],change=reason,
                    evidence=[dict(claim=title,file='source.pdf',page=pg,source='Example p.'+str(pg)+' '+('Fig. 1' if pg==3 else lines[pg-1].split('. ')[0]),quote=lines[pg-1])],**kw)
    plan=dict(case_id='example-only',starting_deck='start.pptx',page_numbers=True,
       deck={'short_title':'Synthetic workload study'},constraints=dict(slides=6,seconds=180,audience='lab'),
       contract={'slide_map':'$evidence_map','verification':'$checks'},slides=[
        slide('cover','Which setting had the shortest latency?',
              'We want a faster setting for this workload. What does a single observation tell us?',1,1,
              'Frame a testable question.',clone_from=0,subtitle='Illustrative measurements for a lab meeting'),
        slide('method','Each setting ran once on the same workload',
              'The workload stays fixed. Each measurement represents one observation, so watch for possible variability.',2,1,
              'Separate design from scope.',layout=1,bullets=['We changed the setting between runs.',
              'We recorded latency in milliseconds.','Shorter latency means less waiting.']),
        slide('figure','Setting C had the shortest observed latency',
              'Read from A to C. Compare the heights against the printed times before interpreting the gap.',3,2,
              'Add the original panel and unit.',layout=1,figure=dict(path=str(out/'panel.png'),fig_id='Fig. 1',
              source='Example p.3',caption='Latency in milliseconds',alt='A 41, B 38 and C 35 milliseconds'),
              bullets=['Latency fell from 41 ms to 35 ms across the settings.','B took 38 ms.']),
        slide('result','The same observations allow a direct comparison',
              'The vertical axis shows latency. These bars display the same runs as the preceding panel.',3,2,
              'Rebuild as native data for editing.',layout=1,chart=dict(kind='column',fig_id='Fig. 1',unit='ms',
              categories=['A','B','C'],series={'Latency':[41,38,35]},source='Example p.3',caption='Latency by setting')),
        slide('table','C took 6 ms less than A in this run',
              'Subtract the observed latency for C from the value for A. This difference applies to this run alone.',4,2,
              'Show arithmetic and baseline.',layout=1,table=dict(header=['Setting','Latency (ms)'],rows=[['A',41],['C',35]]),
              takeaway='41 ms − 35 ms = 6 ms'),
        slide('conclusion','The experiment leaves stability unresolved',
              'A single run cannot show the variability of each setting. Repeated measurements would help test stability.',5,3,
              'State the limit before suggesting further work.',layout=1,
              bullets=['Each setting has only one observation.','The ranking may change across runs.'])])
    plan['slides'][3]['bindings']=[dict(cell=f'chart/Latency/{i}',evidence=0,pattern=x+' {value}',unit='ms') for i,x in enumerate('ABC')]
    plan['slides'][4]['bindings']=[dict(cell=f'table/{i}/1',evidence=0,pattern=x+' {value} ms',unit='ms') for i,x in enumerate('AC')]
    for k,v in enumerate(plan['slides']):
        v['id']='s%02d'%(k+1)
    (out.parent/(out.name+'-plan.json')).write_text(json.dumps(plan,indent=2),encoding='utf8')
    print('Example inputs:',out)


if __name__=='__main__':
    main()
