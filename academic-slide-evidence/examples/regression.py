"""Run after the documented example; never changes its inputs or output."""
from pathlib import Path
import copy, sys, tempfile, time, shutil
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
import common as C
from review import review,Presentation


def main(base,work):
    plan=C.load_json(base/'content_plan.json')
    cat=C.load_json(work/'catalog.json')
    tpl=cat['template.pptx']['path']
    t=time.monotonic()
    def check(name,p,expected=None,path=base):
        r=review(path,tpl,p,cat)
        if expected is None:
            assert not r['errors'],r['errors']
        else:
            assert any(expected in m for m in r['errors']),r['errors']
        print(name,'OK',r['errors'][:2])
    with tempfile.TemporaryDirectory() as d:
        target=Path(d)/'out'
        shutil.copytree(base,target)
        check('control',plan,path=target)
        def change(name,index,key,value,expected):
            p=copy.deepcopy(plan)
            p['slides'][index][key]=value
            check(name,p,expected,target)
        ev=copy.deepcopy(plan['slides'][2]['evidence'])
        ev[0]['page']=2
        check_text=''.join(C.read_text(p['text']) for p in cat['source.pdf']['pages'])
        assert ev[0]['quote'] in check_text
        print('Whole-document substring search accepts the displaced quote')
        change('wrong PDF page',2,'evidence',ev,'unmatched quote')
        change('wrong layout',1,'layout',4,'wrong requested layout')
        change('lost cue',2,'notes','Not present in the file','speaker cue absent')
        ch=copy.deepcopy(plan['slides'][3]['chart'])
        ch['series']['Latency'][0]=99
        change('wrong series',3,'chart',ch,'chart data')
        tab=copy.deepcopy(plan['slides'][4]['table'])
        tab['rows'][0][1]='17'
        change('wrong table',4,'table',tab,'table values')
        change('lost starting slide',5,'from_slides',[],'unaccounted starting slide')
        fig=copy.deepcopy(plan['slides'][2]['figure'])
        fig['fig_id']='Fig. 99'
        change('wrong figure',2,'figure',fig,'figure ID')
        p=copy.deepcopy(plan)
        p['constraints']['seconds']+=10
        check('duration',p,'time allocations',target)
        deck=Presentation(str(target/'deck.pptx'))
        deck.slides[1].shapes.placeholders[1].text='Observed 141 ms'
        deck.save(str(target/'deck.pptx'))
        check('new unsupported numeric claim',plan,'non-verbatim numbers',target)
        (target/'deck.pdf').unlink()
        check('missing PDF',plan,'missing PDF page',target)
    print('Elapsed_s',round(time.monotonic()-t,2))


if __name__=='__main__':
    main(*map(Path,sys.argv[1:]))
