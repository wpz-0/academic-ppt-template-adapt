# -*- coding: utf-8 -*-
"""Steps 3-5 in one command: build -> check -> export -> result.json.

    python run_pipeline.py --template template.pptx --plan content_plan.json \
         --out output_dir [--case /input/case.json] [--source-text work/source_text] [--work work_dir]

Each step is a separate script; if one fails the later steps still run where possible
and result.json records the honest status: complete | partial | failed.
"""
import argparse
import os
import platform
import tempfile
import shutil
from importlib import metadata
from sources import digest
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

HERE = Path(__file__).resolve().parent
CONTRACT_ALIASES = {
    "case_id": ["case_id"], "pptx": ["pptx"], "presentation": ["pptx"], "deck": ["pptx"],
    "pptx_path": ["pptx"], "pdf": ["pdf"], "pdf_path": ["pdf"], "png": ["png_dir"], "png_dir": ["png_dir"],
    "slides": ["slides"], "page_count": ["page_count"], "evidence": ["evidence_map"],
    "evidence_map": ["evidence_map"], "sources": ["sources"], "source_map": ["evidence_map"],
    "status": ["status"], "uncertainty": ["uncertainty"], "change_log": ["change_log"],
    "changes": ["change_log"], "notes": ["speaker_notes"], "checks": ["checks"], "template": ["template"],
    "render": ["render"], "outputs": ["outputs"],
}


def run(script, args):
    t0 = time.time()
    cmd = [sys.executable, str(HERE / script)] + args
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, encoding='utf8',errors='replace',
                           env=dict(os.environ,PYTHONUTF8='1',PYTHONDONTWRITEBYTECODE='1'),timeout=170)
    except subprocess.TimeoutExpired:
        return dict(script=script,returncode=124,seconds=170,stdout_tail=[],stderr_tail=['timeout'])
    tail = (r.stdout or "").strip().splitlines()[-12:]
    err = (r.stderr or "").strip().splitlines()[-3:]
    return {"script": script, "returncode": r.returncode, "seconds": round(time.time() - t0, 1),
            "stdout_tail": tail, "stderr_tail": [e for e in err if "FutureWarning" not in e and "warnings.warn" not in e]}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--case")
    ap.add_argument("--source-text")
    ap.add_argument("--work")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--font-policy", default="keep")
    ap.add_argument("--catalog")
    a = ap.parse_args()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    work = Path(a.work) if a.work else out / "_work"
    work.mkdir(parents=True, exist_ok=True)
    catalog=C.load_json(a.catalog or work/'catalog.json',{})
    work=Path(tempfile.mkdtemp(prefix='run-',dir=str(work)))
    plan = C.load_json(a.plan) or {}
    case = C.load_json(a.case) if a.case else None
    case_id = (case or {}).get("case_id") or (case or {}).get("id") or plan.get("case_id") \
        or (Path(a.case).stem if a.case else None)
    steps, problems = [], []
    draft=dict(case_id=case_id,status='partial',uncertainty=['build pending'],slides=plan.get('slides',[]))
    C.save_json(draft,work/'result.json')
    if not (out/'result.json').exists():
        C.save_json(draft,out/'result.json')
    t0 = time.time()
    steps.append(run("build_deck.py", ["--template", a.template, "--plan", a.plan, "--out", str(work),
                                       "--font-policy", a.font_policy]))
    if not (work / "deck.pptx").is_file():
        problems.append("build produced no deck.pptx: %s" % steps[-1]["stdout_tail"])
    if (work / "deck.pptx").is_file():
        args = ["--deck", str(work / "deck.pptx"), "--template", a.template, "--plan", a.plan, "--out", str(work)]
        if a.source_text:
            args += ["--source-text", a.source_text]
        if not (out/'deck.pptx').exists():
            shutil.copyfile(work/'deck.pptx',out/'deck.pptx')
        steps.append(run("export_deck.py", ["--deck", str(work / "deck.pptx"), "--out", str(work), "--dpi", str(a.dpi)]))
        export = C.load_json(work / "export_report.json")
        steps.append(run("check_deck.py", args + (["--export-report", str(work / "export_report.json")] if export else [])))
    checks = C.load_json(work / "checks.json")
    build = C.load_json(work / "build_report.json")
    export = C.load_json(work / "export_report.json")
    changes = C.load_json(work / "changelog.json", [])
    # ---- copy the deliverables to the output root
    if not (work/'deck.pptx').is_file() and (out/'deck.pptx').is_file():
        C.save_json(dict(draft,status="failed",steps=steps),work/'result.json')
        sys.exit("Build failed. Previous output left intact; diagnostic "+str(work)+" "+str(steps))
    prior=C.load_json(out/'result.json',{})
    for key in prior.get('outputs',{}):
        if key in {'deck.pdf','checks.json','build_report.json','changelog.json','export_report.json','overview.png','audit.json','review.md'} and not (work/key).exists():
            (out/key).unlink(missing_ok=True)
    if prior.get('png_dir')=='png/':
        for old in (out/'png').glob('slide-*.png'):
            if old.stem[6:].isdigit():
                old.unlink()
    moved = {}
    for name in ("deck.pptx", "deck.pdf", "checks.json", "build_report.json", "export_report.json", "changelog.json"):
        src = work / name
        if src.is_file():
            dst = out / name
            if src.resolve() != dst.resolve():
                dst.write_bytes(src.read_bytes())
            moved[name] = name
    if (work / "png").is_dir():
        if (work / "png").resolve() != (out / "png").resolve():
            shutil.copytree(str(work / "png"), str(out / "png"), dirs_exist_ok=True)
        moved["png"] = "png/"
    C.save_json(plan, out / "content_plan.json")
    # ---- structured result
    evidence_map, slides, uncertainty = [], [], list(plan.get("uncertainty") or [])
    for rep in (build or {}).get("slides", []):
        i = rep["index"]
        s = plan["slides"][i] if i < len(plan.get("slides", [])) else {}
        ev = []
        for e in s.get("evidence") or []:
            ev.append(dict(e))
            if e.get("confidence") == "inferred":
                uncertainty.append("slide %d: claim marked as inferred: %s" % (i + 1, e.get("claim")))
        for f in rep.get("flags", []):
            if "overflow" in f or "moved to notes" in f or "missing" in f:
                uncertainty.append("slide %d: %s" % (i + 1, f))
        slides.append({"slide": i + 1, "id": rep.get("id"), "role": rep.get("role"), "claim": rep.get("title"),
                       "layout": rep.get("layout"), "layout_source": rep.get("source"),
                       "font_sizes_pt": rep.get("fonts"), "figures": [im.get("figure") for im in rep.get("images", [])],
                       "speaker_notes_words": rep.get("notes_words"), "flags": rep.get("flags")})
        evidence_map.append({"slide": i + 1, "id": rep.get("id"), "claim": rep.get("title"), "evidence": ev})
    failures = list((checks or {}).get("failures") or [])
    if not checks or not build or not export:
        failures.append('missing check, build or render log')
    for step in steps:
        if step['returncode']:
            failures.append(step['script']+' failed: '+str(step['stderr_tail'] or step['stdout_tail']))
    if a.case and not case:
        failures.append('missing or invalid case')
    if plan.get('case_id') and plan['case_id']!=case_id:
        failures.append('case_id differs from input')
    audit={}
    if moved.get('deck.pptx'):
        try:
            from review import review
            audit=review(out,a.template,plan,catalog,a.font_policy)
            failures.extend(audit['errors'])
            moved['audit.json']='audit.json'
            moved['review.md']='review.md'
            if (out/'overview.png').exists():
                moved['overview.png']='overview.png'
            for row in audit['slides']:
                if row['slide']<=len(slides):
                    slides[row['slide']-1].update({k:row[k] for k in ('notes','seconds','chain','placeholders','assets','migration','render','visible')})
        except Exception as ex:
            failures.append('audit failed: '+repr(ex))
    for rep in (build or {}).get('slides',[]):
        for flag in rep.get('flags',[]):
            if 'overflow' in flag or 'not found' in flag:
                failures.append('p%d '%(rep['index']+1)+flag)
    if audit.get("slides"):
        evidence_map[:]=[dict(slide=x['slide'],claim=x['claim'],evidence=x['evidence'],
                               unmatched_numbers=x['unmatched_numbers']) for x in audit['slides']]
    if not catalog:
        failures.append('no source catalog: run sources.py first')
    for name,item in catalog.items():
        if not Path(item['path']).is_file() or digest(item['path'])!=item['sha256']:
            failures.append('source changed: '+name)
    ledger={}
    try:
        from ledger import record
        old=C.load_json(out/'ledger.json',{}) if prior.get('case_id')==case_id else {}
        ledger=record(plan,out,old,catalog)
        moved['ledger.json']='ledger.json'
        failures.extend(ledger['errors'])
        uncertainty.extend(ledger['warnings'])
        C.save_json(plan,work/'content_plan.json')
    except Exception as exc:
        failures.append('ledger failed: '+repr(exc))
    uncertainty.extend(audit.get('review',[]))
    if plan.get('limitations'):
        failures.append('see reported limitations')
    if (build or {}).get("errors"):
        failures = failures + ["slide build errors: %s" % [(e.get("id"), e.get("error")) for e in build["errors"]]]
    if not (out / "deck.pdf").is_file():
        failures.append("no PDF export")
    lost = ["slide %d: %s" % (s["slide"], f) for s in slides for f in (s.get("flags") or [])
            if "figure file missing" in f or f.startswith("cannot rasterise") or f.startswith("unsupported image")]
    if lost:
        failures.extend(lost)
        uncertainty.extend(lost)
    import importlib
    for ext in ['scoped', 'objects']:
        try:
            rows=importlib.import_module(ext).audit(plan,catalog,out,failures,uncertainty)
            C.save_json(rows,out/(ext+'.json'))
            moved[ext+'.json']=ext+'.json'
        except Exception as exc:
            failures.append(ext+' failed: '+repr(exc))
    status = "complete" if (moved.get("deck.pptx") and moved.get("deck.pdf") and not failures) else \
        ("partial" if moved.get("deck.pptx") else "failed")
    result = {
        "case_id": case_id,
        "status": status,
        "inputs": {"case": str(a.case) if a.case else None, "template": str(a.template),
                   "plan": "content_plan.json", "source_text_dir": a.source_text,
                   "slide_count_requested": len(plan.get("slides") or [])},
        "outputs": dict(moved, content_plan="content_plan.json"),
        "pptx": "deck.pptx" if moved.get("deck.pptx") else None,
        "pdf": "deck.pdf" if moved.get("deck.pdf") else None,
        "png_dir": "png/" if moved.get("png") else None,
        "page_count": (export or {}).get("pptx_slides") or (build or {}).get("slide_count"),
        "slides": slides,
        "evidence_map": evidence_map,
        "sources": sorted(set(e["source"] for m in evidence_map for e in m["evidence"] if e.get("source"))),
        "speaker_notes": {str(s["slide"]): s.get("notes","")
                          for s in slides},
        "checks": {"status": (checks or {}).get("status"), "passed": (checks or {}).get("passed"),
                   "warnings": (checks or {}).get("warnings"), "failures": failures},
        "render": {k: (export or {}).get(k) for k in ("engine", "pptx_slides", "pdf_pages", "png_count",
                                                       "page_count_consistent", "pptx_fonts", "pdf_fonts",
                                                       "pdf_fonts_not_declared_in_pptx", "titles_missing_in_pdf")},
        "template": {"file": str(a.template), "theme": (build or {}).get("theme"),
                     "font_fallbacks": (build or {}).get("font_fallbacks")},
        "uncertainty": uncertainty,
        "limitations": list(plan.get("limitations") or []) + problems + [
            "Text-fit and overflow values are estimates from font metrics, not measured pixels."],
        "change_log": changes,
        "constraints":plan.get("constraints",{}),
        "story":plan.get("story",[]),
        "source_manifest":{k:{'sha256':v['sha256'],'pages':len(v.get('pages',[])),'error':v.get('error')} for k,v in catalog.items()},
        "file_hashes":audit.get("files",{}),
        "review":plan.get('review',{}),
        "audit":moved.get('audit.json'),
        "version":'deck-r5', "revision":ledger.get("revision"), "page_diff":ledger.get("diff",[]),
        "steps": steps,
        "environment": {"os": platform.platform(), "python": sys.version.split()[0],
                        "font_discovery": (build or {}).get("font_discovery")},
        "elapsed_seconds": round(time.time() - t0, 1),
    }
    for lib in ('python-pptx','lxml','Pillow','PyMuPDF'):
        try:
            result['environment'][lib]=metadata.version(lib)
        except metadata.PackageNotFoundError:
            pass
    contract=(case or {}).get('output_contract') or []
    if isinstance(contract,dict):
        fields=contract.get('properties') or contract.get('required_fields') or contract.get('fields') or contract.get('required') or contract
    else:
        fields=contract
    if isinstance(fields,str):
        fields=[fields]
    names=[x.get('name',x.get('field',x.get('key'))) if isinstance(x,dict) else x for x in fields]
    supplied=plan.get('contract',{})
    missing=[]
    for name in names:
        if not isinstance(name,str):
            missing.append(str(name))
            continue
        if name in result:
            if result[name] is None:
                missing.append(name)
            continue
        alias=CONTRACT_ALIASES.get(name.lower(),[None])[0]
        val=supplied.get(name,result.get(alias))
        if isinstance(val,str) and val.startswith('$'):
            val=result.get(val[1:])
        result[name]=val
        if val is None or val=="":
            missing.append(name)
    result['unfilled_contract_fields']=missing
    if missing:
        failures.append('complete top-level contract fields using plan.contract: '+str(missing))
    if failures and status=='complete':
        result['status']=status='partial'
    result["checks"]["status"]="fail" if failures else ("warn" if uncertainty or (checks or {}).get("warnings") else "pass")
    if 'output_contract' not in result:
        result['output_contract']={f:result.get(f) for f in names if isinstance(f,str)}
    for w in audit.get('review',[])[:12]:
        print('  REVIEW',w)
    result['elapsed_seconds']=round(time.time()-t0,2)
    C.save_json(result, out / "result.json")
    print("RESULT %s case=%s slides=%s pptx=%s pdf=%s png=%s checks=%s (%.0fs)" % (
        status.upper(), case_id, result["page_count"], bool(result["pptx"]), bool(result["pdf"]),
        (export or {}).get("png_count"), (checks or {}).get("status"), result["elapsed_seconds"]))
    for x in failures:
        print("  FAIL " + str(x))
    for x in (checks or {}).get("warnings", [])[:8]:
        print("  warn " + str(x))
    print("wrote %s" % (out / "result.json"))


if __name__ == "__main__":
    main()
