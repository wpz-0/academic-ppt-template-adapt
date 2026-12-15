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
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=600)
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
    ap.add_argument("--font-policy", default="substitute-missing")
    a = ap.parse_args()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    work = Path(a.work) if a.work else out / "_work"
    work.mkdir(parents=True, exist_ok=True)
    plan = C.load_json(a.plan) or {}
    case = C.load_json(a.case) if a.case else None
    case_id = plan.get("case_id") or (case or {}).get("case_id") or (case or {}).get("id") \
        or (Path(a.case).stem if a.case else None)
    steps, problems = [], []
    t0 = time.time()
    steps.append(run("build_deck.py", ["--template", a.template, "--plan", a.plan, "--out", str(work),
                                       "--font-policy", a.font_policy]))
    if not (work / "deck.pptx").is_file():
        problems.append("build produced no deck.pptx: %s" % steps[-1]["stdout_tail"])
    if (work / "deck.pptx").is_file():
        args = ["--deck", str(work / "deck.pptx"), "--template", a.template, "--plan", a.plan, "--out", str(work)]
        if a.source_text:
            args += ["--source-text", a.source_text]
        steps.append(run("check_deck.py", args))
        steps.append(run("export_deck.py", ["--deck", str(work / "deck.pptx"), "--out", str(work), "--dpi", str(a.dpi)]))
        export = C.load_json(work / "export_report.json")
        if export:
            steps.append(run("check_deck.py", args + ["--export-report", str(work / "export_report.json")]))
    checks = C.load_json(work / "checks.json")
    build = C.load_json(work / "build_report.json")
    export = C.load_json(work / "export_report.json")
    changes = C.load_json(work / "changelog.json", [])
    # ---- copy the deliverables to the output root
    moved = {}
    for name in ("deck.pptx", "deck.pdf", "checks.json", "build_report.json", "export_report.json", "changelog.json"):
        src = work / name
        if src.is_file():
            dst = out / name
            if src.resolve() != dst.resolve():
                dst.write_bytes(src.read_bytes())
            moved[name] = name
    if (work / "png").is_dir():
        import shutil
        if (work / "png").resolve() != (out / "png").resolve():
            shutil.copytree(str(work / "png"), str(out / "png"), dirs_exist_ok=True)
        moved["png"] = "png/"
        # overview sheets: a few images instead of one view per slide for the visual check
        steps.append(run("contact_sheet.py", ["--png-dir", str(out / "png"), "--out", str(out / "contact")]))
        if any((out / "contact").glob("contact-*.png")):
            moved["contact_sheets"] = "contact/"
    C.save_json(plan, out / "content_plan.json")
    # ---- structured result
    evidence_map, slides, uncertainty = [], [], list(plan.get("uncertainty") or [])
    for rep in (build or {}).get("slides", []):
        i = rep["index"]
        s = plan["slides"][i] if i < len(plan.get("slides", [])) else {}
        ev = []
        for e in s.get("evidence") or []:
            ev.append({"claim": e.get("claim"), "source": e.get("source"), "quote": e.get("quote"),
                       "confidence": e.get("confidence", "grounded" if e.get("quote") else "locator-only")})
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
    failures = (checks or {}).get("failures") or []
    if (build or {}).get("errors"):
        failures = failures + ["slide build errors: %s" % [(e.get("id"), e.get("error")) for e in build["errors"]]]
    if not (out / "deck.pdf").is_file():
        failures.append("no PDF export")
    lost = ["slide %d: %s" % (s["slide"], f) for s in slides for f in (s.get("flags") or [])
            if "figure file missing" in f or f.startswith("cannot rasterise") or f.startswith("unsupported image")]
    if lost:
        failures.extend(lost)
        uncertainty.extend(lost)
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
        "page_count": (export or {}).get("pptx_slides"),
        "slides": slides,
        "evidence_map": evidence_map,
        "sources": sorted(set(e["source"] for m in evidence_map for e in m["evidence"] if e.get("source"))),
        "speaker_notes": {str(s["slide"]): (plan["slides"][s["slide"] - 1].get("notes", "")
                                            if s["slide"] - 1 < len(plan.get("slides", [])) else "")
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
        "steps": steps,
        "environment": {"os": platform.platform(), "python": sys.version.split()[0],
                        "font_discovery": (build or {}).get("font_discovery")},
        "elapsed_seconds": round(time.time() - t0, 1),
    }
    unfilled = []
    contract = (case or {}).get("output_contract") if isinstance(case, dict) else None
    if contract:
        fields = list(contract.keys()) if isinstance(contract, dict) else [str(x) for x in contract]
        filled = {}
        for f in fields:
            target = CONTRACT_ALIASES.get(f.lower())
            filled[f] = result[target[0]] if target else None
            if not target:
                unfilled.append(f)
        result["output_contract"] = filled
    result["unfilled_contract_fields"] = unfilled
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
