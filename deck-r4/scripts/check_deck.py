# -*- coding: utf-8 -*-
"""Step 4: verify the built deck against the template, the plan, the source text and
the export. Machine checks only; they cannot certify the science or the design taste.

    python check_deck.py --deck deck.pptx --template template.pptx --plan plan.json \
         --out out_dir [--source-text work/source_text] [--export-report export_report.json]

Writes <out>/checks.json and prints one line per warning / failure.
"""
import argparse
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

REF = re.compile(r"(?:Figure|Fig\.?|FIG\.?|Table|TABLE|Tab\.|图|表)\s*\.?\s*\d+[A-Za-z]?", re.I)
NUM = re.compile(r"(?<![A-Za-z_\d.])\d+(?:[.,]\d+)*(?:\s?%|％)?")
COVER_ROLES = ("cover",)


def norm_label(s):
    """'Figure 1' / 'Fig.1' / '图 1' -> 'fig.1'; 'Table 2' / '表 2' -> 'tab.2'."""
    s = re.sub(r"\s+", "", s).lower()
    s = re.sub(r"^(figure|fig\.?|fig|\u56fe)", "fig.", s)
    return re.sub(r"^(table|tab\.?|tab|\u8868)", "tab.", s)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--source-text")
    ap.add_argument("--export-report")
    a = ap.parse_args()
    from pptx import Presentation
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    passed, warn, fail = [], [], []
    deck, tpl = Presentation(str(a.deck)), Presentation(str(a.template))
    plan = C.load_json(a.plan) or {}
    spec = plan.get("slides") or []
    sw, sh = deck.slide_width, deck.slide_height
    tpl_layouts = set(l.name for m in tpl.slide_masters for l in m.slide_layouts)
    tpl_size = (round(tpl.slide_width / C.IN, 2), round(tpl.slide_height / C.IN, 2))
    deck_size = (round(sw / C.IN, 2), round(sh / C.IN, 2))
    if tpl_size == deck_size:
        passed.append("slide size kept from template: %.1fx%.1fin" % tpl_size)
    else:
        fail.append("slide size changed: template %s vs deck %s" % (tpl_size, deck_size))
    roles = Counter((s.get("role") or "content") for s in spec)
    for s in spec:
        roles.update(s.get("also_covers",[]))
    pages = []
    fig_ids, all_text, noteless, no_evidence, inherited = [], [], [], [], 0
    min_dpi, distorted, outside, overflows = [], [], [], []
    sizes = {"title": [], "body": [], "caption": []}
    faces = set()
    all_ids=[norm_label(sh.name[8:]) for sl in deck.slides for sh in sl.shapes if sh.name.startswith('Figure: ')]
    all_ids.extend(norm_label(s['chart']['fig_id']) for s in spec if s.get('chart'))
    all_ids.extend(norm_label(s['table']['fig_id']) for s in spec if s.get('table',{}).get('fig_id'))
    for i, slide in enumerate(deck.slides):
        s = spec[i] if i < len(spec) else {}
        role = s.get("role") or "content"
        if slide.slide_layout.name in tpl_layouts:
            inherited += 1
        page = {"slide": i + 1, "id": s.get("id"), "role": role, "layout": slide.slide_layout.name,
                "title": s.get("title"), "overflow": [], "images": [], "flags": []}
        text_parts = []
        for shp in slide.shapes:
            try:
                l, t, w, h = shp.left or 0, shp.top or 0, shp.width or 0, shp.height or 0
            except Exception:
                continue
            if l < -C.IN // 20 or t < -C.IN // 20 or l + w > sw + C.IN // 20 or t + h > sh + C.IN // 20:
                outside.append({"slide": i + 1, "shape": shp.name})
            if shp.has_text_frame and shp.text_frame.text.strip():
                text = shp.text_frame.text
                text_parts.append(text)
                need = C.frame_need_pt(shp.text_frame, C.in_(w - shp.text_frame.margin_left - shp.text_frame.margin_right) * 72)
                have = C.in_(h - shp.text_frame.margin_top - shp.text_frame.margin_bottom) * 72
                if need > have * 1.02:
                    page["overflow"].append({"shape": shp.name, "need_pt": round(need), "have_pt": round(have)})
                name = shp.name.lower()
                key = "caption" if "caption" in name else ("title" if shp == slide.shapes.title else "body")
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size:
                            sizes[key].append(round(r.font.size.pt))
                        if r.font.name:
                            faces.add(r.font.name)
            if shp.shape_type == 13:  # picture
                try:
                    iw, ih = shp.image.size
                    shown = w / float(h)
                    native = iw / float(ih)
                    # crops change the visible ratio: compare the visible area
                    cw = 1 - (shp.crop_left or 0) - (shp.crop_right or 0)
                    ch = 1 - (shp.crop_top or 0) - (shp.crop_bottom or 0)
                    vis_native = (iw * cw) / float(ih * ch) if cw and ch else native
                    dev = abs(shown / vis_native - 1) * 100
                    dpi = iw * cw / (w / float(C.IN))
                    page["images"].append({"shape": shp.name, "distortion_pct": round(dev, 2),
                                           "effective_dpi": round(dpi), "native_px": [iw, ih]})
                    if dev > 2:
                        distorted.append({"slide": i + 1, "shape": shp.name, "pct": round(dev, 1)})
                    if dpi < 96:
                        min_dpi.append({"slide": i + 1, "shape": shp.name, "dpi": round(dpi)})
                    m = re.match(r"Figure:\s*(.+)", shp.name)
                    if m:
                        fig_ids.append(m.group(1).strip())
                except Exception:
                    pass
        if page["overflow"]:
            overflows.extend([dict(x, slide=i + 1) for x in page["overflow"]])
        joined = "\n".join(text_parts)
        clean = " ".join(w for w in joined.split() if "/" not in w and not w.lower().endswith(
            (".png", ".jpg", ".jpeg", ".svg", ".pdf", ".eps")))  # file paths are not figure numbers
        all_text.append(joined)
        for m in REF.finditer(clean):
            if not re.search(r"\d", m.group(0)):
                continue
            label = norm_label(m.group(0))
            ids = [norm_label(f) for f in fig_ids]
            if label not in all_ids:
                page["flags"].append("figure mentioned but not shown/captioned on any slide: %s" % m.group(0))
        has_notes = slide.has_notes_slide and bool(slide.notes_slide.notes_text_frame.text.strip())
        if not has_notes:
            noteless.append(i + 1)
        if role not in COVER_ROLES + ("ending",) and not (s.get("evidence") or []):
            no_evidence.append(i + 1)
        pages.append(page)
    # ---- numbers grounded in the source text
    ungrounded = []
    if a.source_text and Path(a.source_text).is_dir():
        src = ""
        for p in sorted(Path(a.source_text).glob("*.txt")):
            src += C.read_text(p) + "\n"
        norm = lambda x: re.sub(r"\s+", "", x).replace("％", "%")  # noqa: E731
        src_n = norm(src)
        for i, txt in enumerate(all_text):
            if i < len(spec) and (spec[i].get("role") == "cover"):
                continue  # cover dates / names are not paper facts
            for n in set(m.group(0) for m in NUM.finditer(txt)):
                key = norm(n)
                if key in src_n or key.replace(",", "") in src_n.replace(",", ""):
                    continue
                ungrounded.append({"slide": i + 1, "number": n})
    elif a.source_text:
        warn.append("source text folder not found: %s (number grounding skipped)" % a.source_text)
    # ---- export report
    export = C.load_json(a.export_report) if a.export_report else None
    if export:
        if export.get("status") == "export_failed" or not export.get("engine"):
            fail.append("export failed: %s" % "; ".join(export.get("messages") or ["no engine"]))
        elif not export.get("page_count_consistent"):
            fail.append("pptx/pdf/png page count mismatch: %s" % [export.get(k) for k in ("pptx_slides", "pdf_pages", "png_count")])
        else:
            passed.append("pptx, PDF and PNG agree on page count (%s, engine %s)" % (export.get("pptx_slides"), export.get("engine")))
        if export.get("titles_missing_in_pdf"):
            fail.append("titles missing in PDF render: %s" % export["titles_missing_in_pdf"])
        if export.get("pdf_fonts_not_declared_in_pptx"):
            warn.append("fonts in PDF not declared in pptx (possible substitution): %s" % export["pdf_fonts_not_declared_in_pptx"])
        if export.get("declared_fonts_not_in_pdf"):
            warn.append("declared fonts absent from PDF (unused or substituted): %s" % export["declared_fonts_not_in_pdf"])
    else:
        warn.append("no export report: rendering consistency not verified")
    # ---- story / structure
    if len(deck.slides) != len(spec):
        fail.append("deck has %d slides, plan has %d" % (len(deck.slides), len(spec)))
    missing_roles = [r for r in ("cover", "method", "result", "conclusion") if (r!="cover" or len(spec)>3) and r not in roles]
    if missing_roles:
        warn.append("story roles not present: %s" % missing_roles)
    native=sum(1 for slide in deck.slides for sh in slide.shapes if sh.has_chart)
    if native:
        passed.append("%d native charts found" % native)
    if roles.get("figure") or fig_ids or native:
        passed.append("%d labelled images found" % len(fig_ids))
    else:
        warn.append("no figure slides: the deck cites no figure")
    passed.append("%d/%d slides match a template layout name" % (inherited, len(deck.slides)))
    if inherited != len(deck.slides):
        fail.append("%d slides do not use a template layout" % (len(deck.slides) - inherited))
    if noteless:
        warn.append("slides without speaker notes: %s" % noteless)
    if no_evidence:
        warn.append("content slides without an evidence locator: %s" % no_evidence)
    if outside:
        fail.append("shapes outside the slide: %s" % outside)
    if overflows:
        warn.append("possible text overflow (estimated): %s" % [(o["slide"], o["shape"]) for o in overflows])
    if distorted:
        fail.append("distorted pictures: %s" % distorted)
    if min_dpi:
        warn.append("pictures below 96 dpi: %s" % min_dpi)
    for p in pages:
        for f in p["flags"]:
            warn.append("slide %d: %s" % (p["slide"], f))
    if ungrounded:
        warn.append("%d numbers not found verbatim in the source text: %s" % (
            len(ungrounded), sorted(set("%s@%d" % (u["number"], u["slide"]) for u in ungrounded))[:12]))
    unknown = [f for f in sorted(faces) if C.font_installed(f) is False]
    if unknown:
        warn.append("typefaces not installed here (export may substitute): %s" % unknown)
    ladder = {k: sorted(set(v)) for k, v in sizes.items() if v}
    spread = {k: (max(v) - min(v)) for k, v in sizes.items() if v}
    if spread.get("title", 0) > 8:
        warn.append("title sizes vary by %dpt across the deck (%s)" % (spread["title"], ladder["title"]))
    rep = {"deck": str(a.deck), "template": str(a.template), "status": "fail" if fail else ("warn" if warn else "pass"),
           "passed": passed, "warnings": warn, "failures": fail, "slides": pages,
           "font_sizes_pt": ladder, "typefaces": sorted(faces),
           "counts": {"slides": len(deck.slides), "figures": len(fig_ids), "overflow_shapes": len(overflows),
                      "ungrounded_numbers": len(ungrounded), "ungrounded": ungrounded[:40],
                      "template_layout_slides": inherited}}
    C.save_json(rep, out / "checks.json")
    print("CHECK %s  passed=%d warnings=%d failures=%d" % (rep["status"].upper(), len(passed), len(warn), len(fail)))
    for x in passed:
        print("  ok   " + x)
    for x in warn:
        print("  warn " + x)
    for x in fail:
        print("  FAIL " + x)
    sys.exit(1 if fail else 0)


if __name__ == "__main__":
    main()
