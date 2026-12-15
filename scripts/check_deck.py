#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_deck.py - whole-deck consistency and template-inheritance audit.

Usage:
    python check_deck.py deck.pptx --out check_report.json \
        [--template template.pptx] [--pdf deck.pdf] [--previews previews/] \
        [--floor-title 20] [--floor-body 14] [--floor-caption 10]

Checks (each finding: slide, shape, code, severity, message, fix):
  OVERFLOW_EST          estimated text height exceeds the text box (CJK-aware)
  FONT_SIZE_FLOOR       a run is below the readability floor for its role
  FONT_OVERRIDE         a run names a font (breaks theme inheritance)
  COLOR_OVERRIDE        a run carries a hardcoded srgb color
  CONTRAST_LOW          effective text/background contrast < 4.5:1
  IMAGE_DISTORTION      displayed aspect deviates >3% from the (cropped) source
  MISSING_TITLE         layout provides a title but the slide has none
  TITLE_TOO_LONG        title > 60 chars (likely wraps to 3+ lines)
  DUPLICATE_TITLE       same title on two content slides
  MISSING_NOTES         no speaker notes
  LAYOUT_UNUSED         template layouts never used (informational)
  PDF_PAGE_MISMATCH     PDF page count != slide count
  PDF_FONT_SUBSTITUTION a PDF font is not embedded / is a fallback family
  BLANK_PAGE            a rendered page is almost entirely white

Exit codes: 0 no error-level findings, 1 errors found, 2 unreadable input.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import (  # noqa: E402
    BODY_TYPES, DEFAULT_FLOORS, contrast_ratio, effective_geometry, effective_size_pt,
    effective_text_color, emu_to_pt, estimate_text_height_pt, force_utf8_stdout,
    layout_caps, master_text_styles, open_pptx, ph_type_name, picture_native_size,
    slide_background_hex, slide_text, slide_title_text, theme_of, write_json,
    wrap_lines,
)


def _iter_runs(shape):
    if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
        return
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if r.text.strip():
                yield p, r


def _role_of_shape(shape, slide):
    name = (shape.name or "").upper()
    if (name.startswith("PPTX_FURNITURE") or name.startswith("PPTX_EVIDENCE")
            or name.startswith("PPTX_CAPTION") or name.startswith("PPTX_MARKER")):
        return "caption"
    try:
        if shape == slide.shapes.title:
            return "title"
    except Exception:  # noqa: BLE001
        pass
    t = ph_type_name(shape) if shape.is_placeholder else ""
    if t == "TITLE" or t == "CENTER_TITLE":
        return "title"
    if t in ("FOOTER", "SLIDE_NUMBER", "DATE"):
        return "caption"
    return "body"


def _picture_aspect(shape):
    try:
        nw, nh = shape.image.size
    except Exception:  # noqa: BLE001
        return None, None
    cl, cr = shape.crop_left or 0, shape.crop_right or 0
    ct, cb = shape.crop_top or 0, shape.crop_bottom or 0
    eff_w = nw * (1 - cl - cr)
    eff_h = nh * (1 - ct - cb)
    if not eff_h or not shape.height:
        return None, None
    return (eff_w / eff_h), (shape.width / shape.height)


def check_deck(prs, template_prs=None, pdf=None, previews=None, floors=None):
    floors = floors or DEFAULT_FLOORS
    findings = []
    metrics = {"slides": len(prs.slides), "layouts_used": {}, "runs": 0,
               "size_overrides": 0, "font_overrides": 0, "color_overrides": 0,
               "pictures": 0, "notes_missing": 0}
    template_layouts = set()
    if template_prs is not None:
        for m in template_prs.slide_masters:
            for lay in m.slide_layouts:
                template_layouts.add(lay.name)

    titles = {}
    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        master = layout.slide_master if layout is not None else None
        styles = master_text_styles(master) if master is not None else {}
        themes = {t["master"]: t for t in theme_of(prs)}
        colors = (themes.get(master.name or "Slide Master") or {}).get("colors", {}) if master else {}
        bg = slide_background_hex(slide, master, colors) if master else "#FFFFFF"
        metrics["layouts_used"][layout.name if layout else "?"] = \
            metrics["layouts_used"].get(layout.name if layout else "?", 0) + 1

        if layout is not None and layout_caps(layout)["has_title"] and not slide_title_text(slide).strip():
            findings.append({"slide": i, "code": "MISSING_TITLE", "severity": "error",
                             "message": "layout provides a title but the slide has none",
                             "fix": "write a one-sentence claim into the title placeholder"})
        title = slide_title_text(slide).strip()
        if title:
            if len(title) > 60:
                findings.append({"slide": i, "code": "TITLE_TOO_LONG", "severity": "warn",
                                 "message": "title is %d chars" % len(title),
                                 "fix": "shorten to one speakable claim (<= 40 chars ideal)"})
            if title in titles:
                findings.append({"slide": i, "code": "DUPLICATE_TITLE", "severity": "warn",
                                 "message": "same title as slide %d" % titles[title],
                                 "fix": "differentiate the page claim"})
            titles[title] = i

        has_notes = bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())
        if not has_notes:
            metrics["notes_missing"] += 1
            findings.append({"slide": i, "code": "MISSING_NOTES", "severity": "warn",
                             "message": "no speaker notes", "fix": "add the talking script + evidence block"})

        for shape in slide.shapes:
            is_picture = shape.shape_type == 13
            if not is_picture:
                try:
                    shape.image  # PlaceholderPicture exposes .image
                    is_picture = True
                except Exception:  # noqa: BLE001
                    pass
            if is_picture:
                metrics["pictures"] += 1
                native, shown = _picture_aspect(shape)
                if native and shown and abs(native - shown) / max(native, 0.01) > 0.03:
                    findings.append({"slide": i, "code": "IMAGE_DISTORTION", "severity": "error",
                                     "message": "aspect %.3f -> %.3f" % (native, shown),
                                     "fix": "insert with native aspect (fit) or center-crop, never stretch"})
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            role = _role_of_shape(shape, slide)
            paras = []
            for p, r in _iter_runs(shape):
                metrics["runs"] += 1
                size = effective_size_pt(shape, p, r, layout, styles)
                run_role = role
                if (shape.name or "").startswith("PPTX_BODY_WITH_CAPTION") and r.font.size is not None \
                        and abs(r.font.size.pt - floors["caption"]) < 0.2:
                    run_role = "caption"
                paras.append({"level": p.level, "text": r.text, "size_pt": size})
                if size and size < floors.get(run_role, floors["body"]):
                    findings.append({"slide": i, "shape": shape.name, "code": "FONT_SIZE_FLOOR",
                                     "severity": "error",
                                     "message": "%.1fpt < %.1fpt floor (%s)" % (size, floors.get(run_role, 14), run_role),
                                     "fix": "raise to the floor and trim/split content instead"})
                fo = None
                from pptx.oxml.ns import qn
                rpr = r._r.find(qn("a:rPr"))
                if rpr is not None:
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        el = rpr.find(qn(tag))
                        if el is not None and el.get("typeface"):
                            fo = el.get("typeface")
                            break
                    if fo:
                        metrics["font_overrides"] += 1
                        findings.append({"slide": i, "shape": shape.name, "code": "FONT_OVERRIDE",
                                         "severity": "warn", "message": "run names font %s" % fo,
                                         "fix": "remove the font name so the theme font is inherited"})
                    fill = rpr.find(qn("a:solidFill"))
                    srgb = fill.find(qn("a:srgbClr")) if fill is not None else None
                    if srgb is not None and srgb.get("val"):
                        metrics["color_overrides"] += 1
                        findings.append({"slide": i, "shape": shape.name, "code": "COLOR_OVERRIDE",
                                         "severity": "warn", "message": "hardcoded color #%s" % srgb.get("val"),
                                         "fix": "use a theme color reference instead of srgbClr"})
                if r.font.size is not None:
                    metrics["size_overrides"] += 1
                col = effective_text_color(r, shape, layout, master, colors)
                ratio = contrast_ratio(col, bg) if col and bg else None
                if ratio is not None and ratio < 4.5:
                    findings.append({"slide": i, "shape": shape.name, "code": "CONTRAST_LOW",
                                     "severity": "warn", "message": "contrast %.2f:1 (%s on %s)" % (ratio, col, bg),
                                     "fix": "rebuild with --fix-contrast or change the theme pair"})
            if paras:
                _, _, gw, gh = effective_geometry(shape, layout, master)
                # a zero-height title placeholder is auto-fit in PowerPoint: it grows
                # to one line, so overflow cannot be judged from its stored height
                if role == "title" and (not gh or gh < 152400):
                    continue
                est, avail, _ = estimate_text_height_pt(
                    paras, gw or shape.width, gh or shape.height, styles)
                is_furniture = (shape.name or "").upper().startswith("PPTX_FURNITURE")
                if est > avail * 1.05 and not is_furniture:
                    findings.append({"slide": i, "shape": shape.name, "code": "OVERFLOW_EST",
                                     "severity": "error",
                                     "message": "estimated %.0fpt in %.0fpt box (%.0f%%)" % (
                                         est, avail, 100 * est / max(avail, 1)),
                                     "fix": "trim bullets, lower level count, shrink to the floor, or split the page"})

    if template_prs is not None and template_layouts:
        unused = sorted(template_layouts - set(metrics["layouts_used"]))
        for name in unused:
            findings.append({"slide": None, "code": "LAYOUT_UNUSED", "severity": "info",
                             "message": "template layout never used: %s" % name,
                             "fix": "use it for its matching page role, or note why it is unsuitable"})

    if pdf and os.path.isfile(pdf):
        pdf_pages = _pdf_page_count(pdf)
        if pdf_pages is not None and pdf_pages != len(prs.slides):
            findings.append({"slide": None, "code": "PDF_PAGE_MISMATCH", "severity": "error",
                             "message": "PDF has %d pages, deck has %d slides" % (pdf_pages, len(prs.slides)),
                             "fix": "re-export the PDF from the final pptx"})
        fonts = _pdf_fonts(pdf)
        metrics["pdf_fonts"] = fonts
        not_embedded = [f for f in fonts if f.get("embedded") is False]
        if not_embedded:
            findings.append({"slide": None, "code": "PDF_FONT_SUBSTITUTION", "severity": "warn",
                             "message": "non-embedded PDF fonts: %s" % ", ".join(
                                 f["name"] for f in not_embedded[:5]),
                             "fix": "install the template fonts or embed them before export"})

    if previews and os.path.isdir(previews):
        blanks = []
        for name in sorted(os.listdir(previews)):
            if not name.lower().endswith((".png", ".jpg")):
                continue
            try:
                ratio = _ink_ratio(os.path.join(previews, name))
            except Exception:  # noqa: BLE001
                continue
            if ratio is not None and ratio < 0.002:
                blanks.append(name)
        if blanks:
            findings.append({"slide": None, "code": "BLANK_PAGE", "severity": "warn",
                             "message": "blank rendered pages: %s" % ", ".join(blanks[:5]),
                             "fix": "inspect these slides; content may be white-on-white or missing"})

    errors = [f for f in findings if f["severity"] == "error"]
    warnings = [f for f in findings if f["severity"] == "warn"]
    return {"passed": not errors, "metrics": metrics, "findings": findings,
            "summary": {"errors": len(errors), "warnings": len(warnings),
                        "info": len([f for f in findings if f["severity"] == "info"])}}


def _pdf_page_count(pdf):
    try:
        import fitz
        doc = fitz.open(pdf)
        n = doc.page_count
        doc.close()
        return n
    except Exception:  # noqa: BLE001
        pass
    try:
        out = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True, timeout=20)
        m = re.search(r"Pages:\s+(\d+)", out.stdout or "")
        return int(m.group(1)) if m else None
    except Exception:  # noqa: BLE001
        return None


def _pdf_fonts(pdf):
    fonts = []
    try:
        out = subprocess.run(["pdffonts", pdf], capture_output=True, text=True, timeout=20)
        for line in (out.stdout or "").splitlines()[2:]:
            parts = line.split()
            if len(parts) >= 5:
                fonts.append({"name": parts[0], "type": parts[1],
                              "embedded": parts[3].lower() == "yes",
                              "subset": parts[4].lower() == "yes"})
    except Exception:  # noqa: BLE001
        pass
    return fonts


def _ink_ratio(path):
    from PIL import Image
    with Image.open(path) as im:
        im = im.convert("L")
        im.thumbnail((400, 400))
        hist = im.histogram()
        total = sum(hist)
        non_white = sum(hist[:245])
        return non_white / total if total else None


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Whole-deck consistency audit")
    ap.add_argument("deck")
    ap.add_argument("--out", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--previews", default=None)
    ap.add_argument("--floor-title", type=float, default=DEFAULT_FLOORS["title"])
    ap.add_argument("--floor-body", type=float, default=DEFAULT_FLOORS["body"])
    ap.add_argument("--floor-caption", type=float, default=DEFAULT_FLOORS["caption"])
    args = ap.parse_args(argv)
    try:
        prs = open_pptx(args.deck)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "reason": str(exc)}, ensure_ascii=False))
        return 2
    tpl = None
    if args.template and os.path.isfile(args.template):
        try:
            tpl = open_pptx(args.template)
        except Exception:  # noqa: BLE001
            tpl = None
    report = check_deck(prs, tpl, args.pdf, args.previews,
                        {"title": args.floor_title, "body": args.floor_body,
                         "caption": args.floor_caption})
    if args.out:
        write_json(args.out, report)
    print(json.dumps({"passed": report["passed"], "summary": report["summary"],
                      "metrics": {k: v for k, v in report["metrics"].items()
                                  if k in ("slides", "runs", "size_overrides", "font_overrides",
                                           "color_overrides", "pictures", "notes_missing")},
                      "out": args.out}, ensure_ascii=False, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
