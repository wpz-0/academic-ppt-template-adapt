#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_deck.py - assemble an editable PPTX from an agent-authored page outline
inside the case template (masters / layouts / theme).

Usage:
    python build_deck.py --outline outline.json --out deck.pptx \
        [--template template.pptx] [--max-slides N] [--report build_report.json] \
        [--floor-title 20] [--floor-body 14] [--floor-caption 10] \
        [--fix-contrast] [--footer "text"] [--no-footer]

Guarantees:
  * every new slide is created through safe_add_slide(layout): real layout
    inheritance, collision-free partnames;
  * no font names and no RGB colors are written. The only explicit typography
    is a font SIZE from the readability ladder, and every override is reported;
  * images keep their aspect ratio (placeholder center-crop or native fit);
  * the capacity ladder is trim -> shrink (never below the floor) -> needs_split;
  * speaker notes carry the talking script, Q&A and the [evidence] block.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import (  # noqa: E402
    AdaptError, BODY_TYPES, DEFAULT_FLOORS, body_level_size, contrast_ratio,
    effective_geometry, effective_size_pt, effective_text_color, emu_to_in,
    estimate_text_height_pt, find_placeholder, force_utf8_stdout, master_text_styles,
    normalize_text_for_match, open_pptx, para_dicts_from_bullets, ph_type_name,
    picture_native_size, resolve_layout, safe_add_slide, sha256_file, sha256_text,
    slide_background_hex, slide_text, theme_of, title_default_size, write_json,
    add_slide_number_field, add_textbox, clear_slides,
)

MIN_BULLETS_AFTER_TRIM = 4
MAX_LEVEL = 4


# ---------------------------------------------------------------------------
# capacity ladder
# ---------------------------------------------------------------------------
def _est(bullets, w, h, styles, sizes):
    paras = para_dicts_from_bullets(bullets, styles, sizes)
    est, avail, _ = estimate_text_height_pt(paras, w, h, styles)
    return est, avail


def fit_bullets(bullets, width_emu, height_emu, master_styles, floors, log):
    """Return (kept, size_overrides, needs_split, raised)."""
    kept = [dict(b) for b in bullets]
    overrides = {}
    raised = {}
    base = {}
    for b in kept:
        lvl = int(b.get("level", 0))
        if lvl not in base:
            base[lvl] = body_level_size(master_styles, lvl)
    for lvl, sz in base.items():
        if sz < floors["body"]:
            raised[lvl] = floors["body"]
            overrides[lvl] = floors["body"]
    if raised:
        log.append({"action": "raise_font_to_floor", "overrides_pt": dict(raised),
                    "floor_pt": floors["body"]})
    h, avail = _est(kept, width_emu, height_emu, master_styles, overrides)
    if h <= avail * 1.02:
        return kept, overrides, False, raised
    while h > avail and any(int(b.get("level", 0)) >= 2 for b in kept):
        deepest = max(int(b.get("level", 0)) for b in kept)
        for i in range(len(kept) - 1, -1, -1):
            if int(kept[i].get("level", 0)) == deepest:
                log.append({"action": "trim_deep_bullet", "level": deepest,
                            "text": kept[i].get("text", "")[:80]})
                kept.pop(i)
                break
        h, avail = _est(kept, width_emu, height_emu, master_styles, overrides)
    while h > avail and len(kept) > MIN_BULLETS_AFTER_TRIM:
        log.append({"action": "trim_tail_bullet", "text": kept[-1].get("text", "")[:80]})
        kept.pop()
        h, avail = _est(kept, width_emu, height_emu, master_styles, overrides)
    if h <= avail * 1.02:
        return kept, overrides, False, raised
    scale = min(1.0, (avail / h) * 0.96)
    for lvl, sz in base.items():
        new = max(floors["body"], round(sz * scale * 2) / 2.0)
        if new < (overrides.get(lvl) or sz):
            overrides[lvl] = new
    if overrides:
        log.append({"action": "shrink_font_sizes", "overrides_pt": dict(overrides),
                    "floor_pt": floors["body"]})
        h2, _ = _est(kept, width_emu, height_emu, master_styles, overrides)
        if h2 <= avail * 1.05:
            return kept, overrides, False, raised
    log.append({"action": "needs_split", "reason": "content exceeds placeholder even at floor size"})
    return kept, overrides, True, raised


EMU_PER_LINE_PLACEHOLDER_HEIGHT = 12700 * 60


def fit_title(title_text, width_emu, size_pt, floors):
    paras = [{"level": 0, "text": title_text, "size_pt": size_pt}]
    _, _, detail = estimate_text_height_pt(paras, width_emu, EMU_PER_LINE_PLACEHOLDER_HEIGHT, None)
    lines = detail[0]["lines"] if detail else 1
    if lines <= 2:
        return None, lines
    shrunk = max(floors["title"], round(size_pt * 0.85 * 2) / 2.0)
    paras[0]["size_pt"] = shrunk
    _, _, detail2 = estimate_text_height_pt(paras, width_emu, EMU_PER_LINE_PLACEHOLDER_HEIGHT, None)
    lines2 = detail2[0]["lines"] if detail2 else 1
    return (shrunk if lines2 <= 2 else None), lines2


def write_paragraphs(tf, bullets, size_overrides=None):
    tf.clear()
    overridden = []
    first = True
    for b in bullets:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        lvl = min(int(b.get("level", 0)), MAX_LEVEL)
        p.level = lvl
        run = p.add_run()
        run.text = str(b.get("text", ""))
        if b.get("bold"):
            run.font.bold = True
        if size_overrides and lvl in size_overrides:
            run.font.size = __import__("pptx.util", fromlist=["Pt"]).Pt(size_overrides[lvl])
            overridden.append(run)
    return overridden


def normalize_bullets(raw):
    out = []
    for b in raw or []:
        if isinstance(b, str):
            if not b.strip():
                continue
            level = 1 if b.startswith((" ", "\t")) else 0
            out.append({"level": level, "text": b.lstrip(" -\t"), "bold": False})
        elif isinstance(b, dict) and str(b.get("text", "")).strip():
            out.append({"level": int(b.get("level", 0)), "text": str(b["text"]),
                        "bold": bool(b.get("bold", False))})
    return out


# ---------------------------------------------------------------------------
# images
# ---------------------------------------------------------------------------
def _native_size(path):
    from PIL import Image
    with Image.open(path) as im:
        return im.size


def _rects_overlap(a, b, tol=9144):
    return not (a[0] + a[2] <= b[0] + tol or b[0] + b[2] <= a[0] + tol or
                a[1] + a[3] <= b[1] + tol or b[1] + b[3] <= a[1] + tol)


def add_caption(slide, caption, prs, pic, floors, actions):
    if pic is not None:
        left, top, width = pic.left, pic.top + pic.height + 9144 * 6, pic.width
    else:
        left, top, width = 457200, prs.slide_height - 685800, prs.slide_width - 914400
    height = 365760
    ph_rects = [(p.left, p.top, p.width, p.height) for p in slide.placeholders
                if p.left is not None and p.top is not None and p is not pic]
    if any(_rects_overlap((left, top, width, height), r) for r in ph_rects):
        top = prs.slide_height - 502920
    tb = slide.shapes.add_textbox(left, top, width, height)
    tb.name = "PPTX_CAPTION"
    tf = tb.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = caption
    from pptx.util import Pt
    run.font.size = Pt(max(floors["caption"], 10.0))
    actions.append({"caption": caption, "placed": "below picture"})


def _append_caption(body, caption, floors):
    from pptx.util import Pt
    p = body.text_frame.add_paragraph()
    run = p.add_run()
    run.text = caption
    run.font.size = Pt(max(floors["caption"], 10.0))
    body.name = "PPTX_BODY_WITH_CAPTION"


def place_figures(slide, figures, prs, layout, master, floors, actions, warnings,
                  caption_body=None, suppress_captions=False):
    if not figures:
        return
    avail = [f for f in figures if f.get("status", "available") == "available"]
    missing = [f for f in figures if f.get("status", "available") != "available"]
    picture_phs = [p for p in slide.placeholders if ph_type_name(p) == "PICTURE"]
    slide_w, slide_h = prs.slide_width, prs.slide_height
    free_imgs = avail[len(picture_phs):]
    free_region = None
    if free_imgs:
        body = find_placeholder(slide, BODY_TYPES)
        if body is not None and body.left is not None:
            x0 = body.left + body.width + 228600
            y0 = body.top
            w_max = slide_w - x0 - 320040
            h_max = body.height
        else:
            x0, y0 = 457200, int(slide_h * 0.42)
            w_max = slide_w - 914400
            h_max = slide_h - y0 - 640080
        if w_max < 1828800:
            x0, w_max = 457200, slide_w - 914400
            y0 = int(slide_h * 0.62)
            h_max = slide_h - y0 - 640080
        free_region = (x0, y0, w_max, h_max)
    for i, fg in enumerate(avail):
        path = fg.get("path", "")
        pic = None
        if not path or not os.path.isfile(path):
            warnings.append("IMAGE_FILE_MISSING:%s - marker box drawn" % path)
            _marker(slide, "[图缺失] %s（声明 available 但文件不存在：%s）" % (
                fg.get("caption", ""), fg.get("locator", "材料中未提供")), prs, floors)
            actions.append({"figure": path, "caption": fg.get("caption"),
                            "status": "declared available but file missing"})
            continue
        try:
            nw, nh = _native_size(path)
        except Exception as exc:  # noqa: BLE001
            warnings.append("IMAGE_UNREADABLE:%s:%s" % (path, type(exc).__name__))
            actions.append({"figure": path, "status": "unreadable"})
            continue
        if i < len(picture_phs):
            ph = picture_phs[i]
            idx = ph.placeholder_format.idx
            try:
                pic = ph.insert_picture(path)
                actions.append({"path": path, "native_px": [nw, nh],
                                "placed_in": "picture placeholder idx=%s" % idx,
                                "aspect_strategy": "center-crop to placeholder"})
            except Exception as exc:  # noqa: BLE001
                warnings.append("PICTURE_INSERT_FAILED:%s:%s" % (path, type(exc).__name__))
                continue
        elif free_region is not None:
            k = len(free_imgs)
            j = i - len(picture_phs)
            x0, y0, w_max, h_max = free_region
            slot_w = (w_max - 182880 * (k - 1)) / k
            slot_x = x0 + j * (slot_w + 182880)
            scale = min(slot_w / nw, h_max / nh)
            w, h = int(nw * scale), int(nh * scale)
            pic = slide.shapes.add_picture(path, int(slot_x), int(y0), width=w, height=h)
            actions.append({"path": path, "native_px": [nw, nh],
                            "placed_in": "free area slot %d/%d" % (j + 1, k),
                            "aspect_strategy": "native-aspect fit"})
        if fg.get("caption") and not suppress_captions:
            if caption_body is not None:
                _append_caption(caption_body, fg["caption"], floors)
                actions.append({"caption": fg["caption"], "placed": "body placeholder"})
            else:
                add_caption(slide, fg["caption"], prs, pic, floors, actions)
    for fg in missing:
        _marker(slide, "[图缺失] %s（源：%s）" % (
            fg.get("caption", ""), fg.get("locator", "材料中未提供")), prs, floors)
        actions.append({"figure": fg.get("path"), "caption": fg.get("caption"),
                        "status": "missing in materials - marked, not fabricated"})


def _marker(slide, text, prs, floors):
    from pptx.util import Pt
    tb = slide.shapes.add_textbox(457200, int(prs.slide_height * 0.62),
                                  prs.slide_width - 914400, 548640)
    tb.name = "PPTX_MARKER"
    tf = tb.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(max(floors["caption"], 10.0))


# ---------------------------------------------------------------------------
# notes + evidence footer
# ---------------------------------------------------------------------------
def notes_text(page):
    parts = []
    if page.get("notes"):
        parts.append(page["notes"])
    qa = page.get("qa") or []
    if qa:
        parts.append("[问答预案]")
        for item in qa[:6]:
            parts.append("Q: %s\nA: %s" % (item.get("q", "?"), item.get("a", "")))
    ev = page.get("evidence")
    items = ev if isinstance(ev, list) else ([ev] if ev else [])
    if items:
        parts.append("[evidence]")
        for e in items:
            parts.append("location=%s | strength=%s" % (
                e.get("locator") or " ".join(x for x in (e.get("source", ""), e.get("location", "")) if x),
                e.get("strength", "")))
            if e.get("quote"):
                parts.append("quote=%s" % e["quote"])
    return "\n\n".join(parts)


def evidence_lines(page):
    ev = page.get("evidence")
    items = ev if isinstance(ev, list) else ([ev] if ev else [])
    locs = []
    for e in items:
        loc = e.get("locator") or " ".join(x for x in (e.get("source", ""), e.get("location", "")) if x)
        if loc:
            locs.append(loc)
    lines = []
    if locs:
        lines.append(("源: " + " | ".join(locs[:3]))[:160])
    if any(e.get("strength") == "gap" for e in items):
        lines.append("⚠ 本页存在证据缺口，见 result.json 不确定性说明")
    return lines


# ---------------------------------------------------------------------------
# page assembly
# ---------------------------------------------------------------------------
def normalize_role(page):
    role = page.get("role") or page.get("type") or "content"
    return {"two_column": "two_content", "comparison": "two_content",
            "backup": "content", "agenda": "content"}.get(role, role)


def _fill_body(prs, slide, page, bullets, master_styles, floors, rep, report, body,
               reserve_pt=0.0):
    from pptx.util import Pt
    _, _, w, h = effective_geometry(body, slide.slide_layout, slide.slide_layout.slide_master)
    if w is None:
        w = int(prs.slide_width * 0.9)
    if h is None:
        h = int(prs.slide_height * 0.6)
    h = max(int(h - reserve_pt * 12700), int(0.3 * 914400))
    kept, overrides, needs_split, raised = fit_bullets(
        bullets, w, h, master_styles, floors, rep["trims"])
    write_paragraphs(body.text_frame, kept, overrides or None)
    est_h, avail_h, _ = estimate_text_height_pt(
        para_dicts_from_bullets(kept, master_styles, overrides or None), w, h, master_styles)
    rep["fit"].update({"est_h_pt": est_h, "avail_h_pt": avail_h,
                       "ratio": round(est_h / max(avail_h, 0.1), 2),
                       "size_overrides_pt": overrides or {},
                       "size_raised_pt": raised or {},
                       "needs_split": needs_split,
                       "trimmed_count": len(bullets) - len(kept)})
    if needs_split:
        rep["warnings"].append("NEEDS_SPLIT: content does not fit even at floor size - split this slide")


def build_page(prs, page, master_styles, floors, report, opts):
    from pptx.util import Inches, Pt
    role = normalize_role(page)
    layout, selection = resolve_layout(prs, {"layout": page.get("layout"), "role": role},
                                       report["warnings"])
    slide = safe_add_slide(prs, layout)
    rep = {"page": page.get("page_no"), "role": role, "layout": layout.name,
           "layout_index": list(prs.slide_masters[0].slide_layouts).index(layout)
           if layout in list(prs.slide_masters[0].slide_layouts) else None,
           "explicit_layout": page.get("layout"), "layout_source": selection,
           "warnings": [], "fit": {}, "trims": [], "figures": [],
           "title": page.get("title", "")}
    report["layout_usage"].append({"page": page.get("page_no"), "role": role,
                                   "layout": layout.name, "selection": selection})

    # title
    title_text = page.get("title", "")
    if page.get("type") == "backup":
        title_text = "备用 | " + title_text
    title_ph = slide.shapes.title
    if title_text:
        if title_ph is None:
            add_textbox(slide, Inches(0.5), Inches(0.25), prs.slide_width - Inches(1.0),
                        Inches(0.9), title_text)
            report["adaptations"].append({"page": page.get("page_no"),
                                          "what": "title text box added",
                                          "why": "layout has no title placeholder"})
            rep["warnings"].append("NO_TITLE_PLACEHOLDER: title in a textbox")
        else:
            _, _, w, _ = effective_geometry(title_ph, layout, layout.slide_master)
            base = title_default_size(master_styles)
            if base < floors["title"]:
                rep["fit"]["title_size_raised_pt"] = floors["title"]
                base = floors["title"]
            override, lines = fit_title(title_text, w or (prs.slide_width - Inches(1.0)), base, floors)
            title_ph.text_frame.text = title_text
            if override:
                for p in title_ph.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(override)
                rep["fit"]["title_size_override_pt"] = override
            if lines > 2:
                rep["warnings"].append("TITLE_TOO_LONG: estimated %d lines - shorten it" % lines)
            rep["fit"]["title_lines_est"] = lines

    # subtitle
    if page.get("subtitle"):
        sub = find_placeholder(slide, ("SUBTITLE",) + BODY_TYPES)
        if sub is not None:
            sub.text_frame.text = page["subtitle"]
        else:
            rep["warnings"].append("NO_SUBTITLE_PLACEHOLDER: subtitle skipped")

    # body
    bullets = normalize_bullets(page.get("bullets"))
    caption_body = None
    suppress_captions = False
    if role == "picture":
        pic_ph = next((p for p in slide.placeholders if ph_type_name(p) == "PICTURE"), None)
        body_ph = find_placeholder(slide, BODY_TYPES)
        if (pic_ph is not None and body_ph is not None and body_ph.top is not None
                and pic_ph.top is not None
                and body_ph.top >= pic_ph.top + (pic_ph.height or 0) - 182880):
            # template's "Picture with Caption" layout: body is the caption area
            caption_body = body_ph
            suppress_captions = True
            caps = [f.get("caption") for f in (page.get("figures") or []) if f.get("caption")]
            body_ph.text_frame.clear()
            first = True
            for cap in caps:
                p = body_ph.text_frame.paragraphs[0] if first else body_ph.text_frame.add_paragraph()
                first = False
                run = p.add_run()
                run.text = cap
                run.font.size = Pt(max(floors["caption"], 10.0))
            body_ph.name = "PPTX_CAPTION_BODY"
    reserve_pt = 18.0 if (caption_body is not None and
                          any(f.get("caption") for f in (page.get("figures") or []))) else 0.0
    if bullets:
        if role == "picture" and caption_body is not None:
            # bullets go beside the picture, never into the caption area
            pic_ph = next((p for p in slide.placeholders if ph_type_name(p) == "PICTURE"), None)
            x = pic_ph.left + pic_ph.width + Inches(0.25)
            w = prs.slide_width - x - Inches(0.35)
            if w >= Inches(2.0):
                tb = slide.shapes.add_textbox(x, pic_ph.top, w, pic_ph.height)
                _fill_body(prs, slide, page, bullets, master_styles, floors, rep, report, tb,
                           reserve_pt=0.0)
            else:
                rep["warnings"].append("BULLETS_OMITTED_PICTURE_LAYOUT: no room beside the picture")
        elif role == "two_content" and len([p for p in slide.placeholders if ph_type_name(p) in BODY_TYPES]) >= 2 \
                and page.get("body_idx") is None:
            bodies = [p for p in slide.placeholders if ph_type_name(p) in BODY_TYPES]
            half = (len(bullets) + 1) // 2
            _fill_body(prs, slide, page, bullets[:half], master_styles, floors, rep, report, bodies[0])
            _fill_body(prs, slide, page, bullets[half:], master_styles, floors, rep, report, bodies[1])
        else:
            body = find_placeholder(slide, BODY_TYPES, prefer_idx=page.get("body_idx"))
            if body is None:
                body = find_placeholder(slide, ("SUBTITLE",) + BODY_TYPES)
            if body is None:
                body = slide.shapes.add_textbox(Inches(0.6), Inches(1.4),
                                                prs.slide_width - Inches(1.2),
                                                prs.slide_height - Inches(2.4))
                report["adaptations"].append({"page": page.get("page_no"),
                                              "what": "body text box added",
                                              "why": "layout has no body placeholder"})
                rep["warnings"].append("NO_BODY_PLACEHOLDER: bullets in a textbox")
            _fill_body(prs, slide, page, bullets, master_styles, floors, rep, report, body,
                       reserve_pt=reserve_pt)
            # picture layout with a tiny body: put the caption in its own textbox
            # instead of asking for a split that would separate figure and caption
            if role == "picture" and rep["fit"].get("needs_split") and caption_body is not None:
                caption_body = None
                rep["trims"] = []
                rep["warnings"] = [w for w in rep["warnings"] if not w.startswith("NEEDS_SPLIT")]
                _fill_body(prs, slide, page, bullets, master_styles, floors, rep, report, body,
                           reserve_pt=0.0)

    place_figures(slide, page.get("figures") or [], prs, layout, layout.slide_master,
                  floors, rep["figures"], rep["warnings"], caption_body=caption_body,
                  suppress_captions=suppress_captions)
    # evidence footer
    for line in evidence_lines(page):
        add_textbox(slide, Inches(0.5), prs.slide_height - Inches(0.42),
                    prs.slide_width - Inches(1.0), Inches(0.32), line,
                    size_pt=floors["caption"], name="PPTX_EVIDENCE_FOOTER")

    # notes
    nt = notes_text(page)
    if nt:
        slide.notes_slide.notes_text_frame.text = nt

    rep["evidence"] = page.get("evidence")
    rep["text_hash"] = sha256_text(slide_text(slide))
    return rep


# ---------------------------------------------------------------------------
# template + budget
# ---------------------------------------------------------------------------
def enforce_budget(pages, max_slides, report):
    content = [p for p in pages if p.get("type") != "backup"]
    over = len(content) - max_slides
    if over <= 0:
        return pages
    order = {"P3": 0, "P2": 1, "P1": 2, "P0": 3}
    demoted = []
    rank = sorted(range(len(pages)), key=lambda i: order.get(pages[i].get("priority", "P1"), 2))
    for idx in rank:
        if over <= 0:
            break
        p = pages[idx]
        if p.get("type") in ("title", "closing") or p.get("priority") == "P0" or p.get("type") == "backup":
            continue
        p["type"] = "backup"
        demoted.append({"page": p.get("page_no"), "title": p.get("title"),
                        "priority": p.get("priority", "P1")})
        over -= 1
    if demoted:
        report["demotions"] = demoted
        report["warnings"].append("slide budget exceeded: %d page(s) demoted to backup" % len(demoted))
    return pages


def reorder_backups(pages, report):
    backups = [p for p in pages if p.get("type") == "backup"]
    others = [p for p in pages if p.get("type") != "backup"]
    if backups and pages and pages[-1].get("type") != "backup":
        report["backup_pages_moved_to_end"] = [p.get("page_no") for p in backups]
        return others + backups
    return pages


def load_template(path, report):
    if path and os.path.isfile(path):
        try:
            prs = open_pptx(path)
            clear_slides(prs)
            report["template"] = {"path": os.path.abspath(path), "sha256": sha256_file(path),
                                  "source": "case template", "sample_slides_cleared": True,
                                  "slide_size_emu": [prs.slide_width, prs.slide_height]}
            return prs
        except AdaptError as exc:
            report["warnings"].append("TEMPLATE_UNREADABLE:%s - using default template (%s)" % (path, exc))
    elif path:
        report["warnings"].append("TEMPLATE_MISSING:%s - using default template" % path)
    report["template"] = {"source": "default python-pptx template"}
    return None


def main(argv=None):
    force_utf8_stdout()
    from pptx import Presentation
    from pptx.util import Pt
    ap = argparse.ArgumentParser(description="Template-faithful academic deck assembler")
    ap.add_argument("--outline", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--max-slides", type=int, default=0)
    ap.add_argument("--report", default=None)
    ap.add_argument("--floor-title", type=float, default=DEFAULT_FLOORS["title"])
    ap.add_argument("--floor-body", type=float, default=DEFAULT_FLOORS["body"])
    ap.add_argument("--floor-caption", type=float, default=DEFAULT_FLOORS["caption"])
    ap.add_argument("--fix-contrast", action="store_true")
    ap.add_argument("--footer", default=None)
    ap.add_argument("--no-footer", action="store_true")
    args = ap.parse_args(argv)
    floors = {"title": args.floor_title, "body": args.floor_body, "caption": args.floor_caption}

    if not os.path.isfile(args.outline):
        print(json.dumps({"status": "error", "reason": "OUTLINE_NOT_FOUND:%s" % args.outline},
                         ensure_ascii=False))
        return 2
    try:
        with open(args.outline, "r", encoding="utf-8") as fh:
            outline = json.load(fh)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "error", "reason": "OUTLINE_UNREADABLE:%s" % type(exc).__name__},
                         ensure_ascii=False))
        return 2
    for key in ("case_id", "pages"):
        if key not in outline:
            print(json.dumps({"status": "error", "reason": "outline missing key %r" % key}))
            return 2
    pages = outline["pages"]
    for i, p in enumerate(pages, 1):
        if "title" not in p:
            print(json.dumps({"status": "error", "reason": "page %d has no title" % i}))
            return 2

    report = {"case_id": outline.get("case_id"), "mode": "new", "template": {},
              "adaptations": [], "warnings": [], "demotions": [], "figure_status": [],
              "layout_usage": [], "slides": [], "needs_split_slides": [], "floors_pt": floors,
              "hard_rules": ["safe_add_slide(layout) real layout clones",
                             "no font names / RGB colors written; sizes only, via the ladder",
                             "images aspect-preserved (placeholder center-crop or native fit)"]}
    prs = load_template(args.template, report)
    if prs is None:
        prs = Presentation()
    master = prs.slide_masters[0]
    master_styles = master_text_styles(master)
    if args.max_slides:
        pages = enforce_budget(pages, args.max_slides, report)
    pages = reorder_backups(pages, report)

    total = len(pages)
    for n, page in enumerate(pages, 1):
        rep = build_page(prs, page, master_styles, floors, report, args)
        rep["slide_no"] = n
        # footer + page number (consistent batch-wide furniture)
        if not args.no_footer:
            _add_furniture(prs, prs.slides[len(prs.slides) - 1], page, n, total, args, floors, report)
        report["slides"].append(rep)

    if args.fix_contrast:
        _fix_contrast_deck(prs, report)

    try:
        d = os.path.dirname(os.path.abspath(args.out))
        if d:
            os.makedirs(d, exist_ok=True)
        prs.core_properties.title = outline.get("deck_title") or outline.get("case_id") or "Academic deck"
        prs.save(args.out)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "failed", "reason": "SAVE_FAILED:%s" % type(exc).__name__},
                         ensure_ascii=False))
        return 2

    report["needs_split_slides"] = [s["page"] or (i + 1) for i, s in enumerate(report["slides"])
                                    if s.get("fit", {}).get("needs_split")]
    report["deck"] = os.path.abspath(args.out)
    report["slide_count"] = len(report["slides"])
    report["template"] = report.get("template", {})
    report["status"] = "partial" if (report["needs_split_slides"] or report["warnings"] or
                                     any(s["warnings"] for s in report["slides"])) else "ok"
    if args.report:
        write_json(args.report, report)
    print(json.dumps({k: report[k] for k in ("status", "deck", "slide_count", "needs_split_slides")} |
                     {"warnings": report["warnings"] + [w for s in report["slides"] for w in s.get("warnings", [])]},
                     ensure_ascii=False, indent=2))
    return 0


def _add_furniture(prs, slide, page, n, total, args, floors, report):
    from pptx.util import Inches, Pt
    layout = slide.slide_layout
    # slide number: use the layout's slide-number placeholder geometry when present
    sn = None
    for ph in layout.placeholders:
        if ph_type_name(ph) == "SLIDE_NUMBER":
            sn = ph
            break
    if (sn is not None and sn.left is not None and sn.top is not None
            and sn.left > 0 and sn.top > 0):
        left, top, width, height = sn.left, sn.top, sn.width or Inches(0.6), sn.height or Inches(0.3)
    else:
        left, top, width, height = (prs.slide_width - Inches(0.9),
                                    prs.slide_height - Inches(0.45), Inches(0.6), Inches(0.3))
    tb_num = add_slide_number_field(slide, left, top, width, height, floors["caption"], n)
    tb_num.name = "PPTX_FURNITURE_SLIDENUM"
    footer_text = args.footer if args.footer is not None else page.get("footer")
    if footer_text:
        add_textbox(slide, Inches(0.5), prs.slide_height - Inches(0.45),
                    prs.slide_width - Inches(1.6), Inches(0.3), footer_text,
                    size_pt=floors["caption"], name="PPTX_FURNITURE_FOOTER")


def _fix_contrast_deck(prs, report):
    """Raise text contrast to >=4.5 using theme colors; recorded, never RGB."""
    from pptx.dml.color import MSO_THEME_COLOR
    from pptx.util import Pt
    fixes = []
    for master in prs.slide_masters:
        styles = master_text_styles(master)
        themes = {t["master"]: t for t in theme_of(prs)}
        colors = (themes.get(master.name or "Slide Master") or {}).get("colors", {})
        for slide in prs.slides:
            if slide.slide_layout.slide_master != master:
                continue
            slide_no = list(prs.slides).index(slide) + 1
            bg = slide_background_hex(slide, master, colors)
            for shp in slide.shapes:
                if not getattr(shp, "has_text_frame", False) or not shp.has_text_frame:
                    continue
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        col = effective_text_color(r, shp, slide.slide_layout, master, colors)
                        ratio = contrast_ratio(col, bg) if col and bg else None
                        if ratio is not None and ratio < 4.5:
                            best, best_ratio = None, ratio
                            for key in ("lt1", "dk1", "lt2", "dk2"):
                                cand = colors.get(key)
                                cr = contrast_ratio(cand, bg) if cand and bg else None
                                if cr and cr > best_ratio:
                                    best, best_ratio = key, cr
                            if best:
                                r.font.color.theme_color = {
                                    "lt1": MSO_THEME_COLOR.BACKGROUND_1,
                                    "dk1": MSO_THEME_COLOR.TEXT_1,
                                    "lt2": MSO_THEME_COLOR.BACKGROUND_2,
                                    "dk2": MSO_THEME_COLOR.TEXT_2}[best]
                                fixes.append({"slide": slide_no, "from": col,
                                              "to": best, "contrast": best_ratio})
    report["contrast_fixes"] = fixes
    if fixes:
        report["warnings"].append("CONTRAST_FIXED: %d runs raised to >=4.5 with theme colors" % len(fixes))


if __name__ == "__main__":
    sys.exit(main())
