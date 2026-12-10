# -*- coding: utf-8 -*-
"""Step 1: look before acting. Report the tool chain, the case inputs and the template
structure (masters, layouts, placeholders, theme fonts/colours) as JSON + short text.

    python inspect_case.py --input-dir /input --out work_dir [--template path.pptx]

Never assumes a case schema: it prints the keys of case.json and every file found.
The template to analyse is: --template, else case.json fields that point to a .pptx
(template/template_path/template_file/pptx/deck), else the only .pptx in the input dir.
"""
import argparse
import importlib.util
import json
import os
import platform
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402


def walk(d):
    out = []
    for p in sorted(Path(d).rglob("*")):
        if p.is_file():
            out.append({"path": str(p), "rel": str(p.relative_to(d)), "bytes": p.stat().st_size,
                        "ext": p.suffix.lower()})
    return out


def find_pptx(case, files, base):
    keys = ("template", "template_path", "template_file", "pptx", "deck", "starting_deck")
    for k in keys:
        v = case.get(k) if isinstance(case, dict) else None
        if isinstance(v, str) and v.lower().endswith(".pptx"):
            for cand in (base / v, Path(v)):
                if cand.is_file():
                    return cand
    nested = []
    if isinstance(case, dict):
        for v in case.values():
            if isinstance(v, dict):
                nested.append(v)
    for d in nested:
        for k in keys:
            v = d.get(k)
            if isinstance(v, str) and v.lower().endswith(".pptx"):
                for cand in (base / v, Path(v)):
                    if cand.is_file():
                        return cand
    cands = [Path(f["path"]) for f in files if f["ext"] == ".pptx" and not os.path.basename(f["path"]).startswith("~$")]
    return cands[0] if len(cands) == 1 else None


def template_report(pptx):
    from pptx import Presentation
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    prs = Presentation(str(pptx))
    rep = {"file": str(pptx), "slide_size_in": [round(prs.slide_width / C.IN, 2), round(prs.slide_height / C.IN, 2)],
           "slide_count": len(prs.slides), "masters": [], "layouts": []}
    try:
        from lxml import etree
        root = etree.fromstring(prs.slide_masters[0].part.part_related_by(RT.THEME).blob)
        cs = root.find(".//" + C.qn("a:clrScheme"))
        colors = {}
        for child in cs:
            el = child.find(C.qn("a:srgbClr"))
            if el is None:
                el = child.find(C.qn("a:sysClr"))
            colors[etree.QName(child).localname] = el.get("val") or el.get("lastClr") if el is not None else None
        fs = root.find(".//" + C.qn("a:fontScheme"))
        fonts = {}
        for tag in ("a:majorFont", "a:minorFont"):
            node = fs.find(C.qn(tag))
            fonts[tag[2:]] = {
                "latin": node.find(C.qn("a:latin")).get("typeface"),
                "ea": node.find(C.qn("a:ea")).get("typeface"),
                "hans": next((f.get("typeface") for f in node.findall(C.qn("a:font"))
                              if f.get("script") == "Hans"), None)}
        rep["theme"] = {"colors": colors, "fonts": fonts}
    except Exception as e:
        rep["theme"] = {"error": str(e)}
    for m in prs.slide_masters:
        rep["masters"].append({"name": m.name, "shapes": len(m.shapes),
                               "layouts": [l.name for l in m.slide_layouts]})
    for m in prs.slide_masters:
        for i, l in enumerate(m.slide_layouts):
            phs = []
            for ph in l.placeholders:
                t = ph.placeholder_format.type
                phs.append({"idx": ph.placeholder_format.idx, "type": t.name if t is not None else "",
                            "name": ph.name,
                            "box_in": [round(v / C.IN, 2) if v is not None else None
                                       for v in (ph.left, ph.top, ph.width, ph.height)]})
            rep["layouts"].append({"index": len(rep["layouts"]), "name": l.name, "master": m.name,
                                   "placeholders": phs, "shapes": len(l.shapes)})
    rep["slides"] = []
    for i, s in enumerate(prs.slides):
        texts = [sh.text_frame.text.replace("\n", " / ")[:60] for sh in s.shapes
                 if sh.has_text_frame and sh.text_frame.text.strip()]
        rep["slides"].append({"index": i, "layout": s.slide_layout.name, "shapes": len(s.shapes),
                              "pictures": sum(1 for sh in s.shapes if sh.shape_type == 13),
                              "texts": texts[:4]})
    return rep


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input-dir", default="/input")
    ap.add_argument("--out", default="work")
    ap.add_argument("--template")
    a = ap.parse_args()
    base = Path(a.input_dir)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    rep = {"os": platform.platform(), "python": sys.version.split()[0],
           "modules": {}, "tools": {}, "dirs": {}}
    for m in ("pptx", "pymupdf", "fitz", "PIL", "matplotlib", "docx", "win32com"):
        try:
            rep["modules"][m] = bool(importlib.util.find_spec(m))
        except (ImportError, ValueError):
            rep["modules"][m] = False
    for t in ("soffice", "libreoffice", "pdftoppm", "pdftotext", "pdfimages", "pdffonts", "fc-list", "gs", "tesseract"):
        rep["tools"][t] = shutil.which(t)
    rep["soffice"] = C.find_soffice()
    for d in ("/app/work", "/app/output", str(out), str(out / "x")):
        try:
            Path(d).mkdir(parents=True, exist_ok=True)
            probe = Path(d) / (".w" if d.endswith("x") else ".write_probe")
            probe.write_text("ok", encoding="utf-8")
            probe.unlink()
            rep["dirs"][d] = "writable"
        except OSError as e:
            rep["dirs"][d] = "NOT writable: %s" % e
    rep["installed_fonts"] = len(C.installed_font_families())
    case = C.load_json(base / "case.json") if (base / "case.json").is_file() else None
    rep["case_keys"] = sorted(case.keys()) if isinstance(case, dict) else None
    rep["output_contract"] = case.get("output_contract") if isinstance(case, dict) else None
    files = walk(base) if base.is_dir() else []
    rep["files"] = files
    pptx = Path(a.template) if a.template else (find_pptx(case, files, base) if case is not None else None)
    if pptx is None and files:
        cands = [Path(f["path"]) for f in files if f["ext"] == ".pptx"]
        pptx = cands[0] if cands else None
    rep["template"] = str(pptx) if pptx else None
    if pptx:
        try:
            rep["template_report"] = template_report(pptx)
        except Exception as e:
            rep["template_error"] = "%s: %s" % (type(e).__name__, e)
    C.save_json(rep, out / "inspection.json")
    # ---- short human-readable summary
    print("ENV  python %s | python-pptx:%s pymupdf:%s PIL:%s | soffice:%s | fonts:%s" % (
        rep["python"], rep["modules"]["pptx"], rep["modules"]["pymupdf"] or rep["modules"]["fitz"],
        rep["modules"]["PIL"], rep["soffice"] or "MISSING", rep["installed_fonts"] or "unknown"))
    if not rep["modules"]["pptx"]:
        print("ACTION python-pptx missing -> python -m pip install python-pptx")
    bad = [d for d, s in rep["dirs"].items() if s != "writable"]
    for d in bad:
        print("DIR  %s: %s" % (d, rep["dirs"][d]))
    print("CASE keys: %s" % rep["case_keys"])
    if rep["output_contract"] is not None:
        print("CASE output_contract: %s" % json.dumps(rep["output_contract"], ensure_ascii=False)[:600])
    for f in files:
        print("FILE %-10s %8d  %s" % (f["ext"] or "-", f["bytes"], f["rel"]))
    tr = rep.get("template_report")
    if tr:
        print("TEMPLATE %.1fx%.1fin slides=%d masters=%d" % (
            tr["slide_size_in"][0], tr["slide_size_in"][1], tr["slide_count"], len(tr["masters"])))
        th = tr.get("theme", {})
        print("THEME fonts=%s colors=%s" % (th.get("fonts"), th.get("colors")))
        for l in tr["layouts"]:
            print("LAYOUT %2d %-28s ph=%s" % (l["index"], l["name"], [
                "%s%s@%s" % (p["type"] or "?", p["idx"], p["box_in"]) for p in l["placeholders"]]))
        for s in tr["slides"]:
            print("SLIDE  %2d layout=%-24s pics=%d %s" % (s["index"], s["layout"], s["pictures"], s["texts"]))
    elif rep.get("template_error"):
        print("TEMPLATE unreadable: %s" % rep["template_error"])
    print("saved %s" % (out / "inspection.json"))


if __name__ == "__main__":
    main()
