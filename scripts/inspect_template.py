#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""inspect_template.py - read-only capability manifest of a PowerPoint template.

Usage:
    python inspect_template.py --template template.pptx --out manifest.json [--quiet]

Output: JSON with slide size, themes (colors + fonts), master text ladders,
every layout's placeholders (idx/type/geometry/effective size), capability
flags, anomalies, a role->layout suggestion table and the content box.

The manifest is the evidence that later slides really inherit the template:
build_deck.py selects layouts from it and check_deck.py re-audits inheritance.

Exit codes: 0 ok, 2 unreadable/missing file.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import (  # noqa: E402
    AdaptError, DEFAULT_FLOORS, body_level_size, effective_geometry, emu_to_in,
    emu_to_pt, force_utf8_stdout, layout_caps, master_text_styles, open_pptx,
    ph_type_name, score_layout_for_role, sha256_file, suggest_layouts,
    theme_of, title_default_size, write_json, font_available, BODY_TYPES,
)

ROLE_ORDER = ["title", "section", "content", "two_content", "picture", "closing"]


def _anomalies_for_layout(layout, caps, index):
    out = []
    if not caps["has_title"] and not caps["has_center_title"]:
        out.append({"code": "NO_TITLE_PLACEHOLDER", "detail": "layout %d" % index})
    if caps["body_count"] == 0:
        out.append({"code": "NO_BODY_PLACEHOLDER", "detail": "layout %d" % index})
    if caps["picture_count"] == 0:
        out.append({"code": "NO_PICTURE_PLACEHOLDER", "detail": "layout %d" % index})
    for ph in layout.placeholders:
        try:
            _, _, w, h = effective_geometry(ph, layout, layout.slide_master)
        except Exception:  # noqa: BLE001
            continue
        if ph_type_name(ph) in BODY_TYPES and w and h:
            if emu_to_in(h) < 0.8:
                out.append({"code": "TINY_BODY_PLACEHOLDER",
                            "detail": "layout %d idx %s height %.2fin" % (
                                index, ph.placeholder_format.idx, emu_to_in(h) or 0)})
    return out


def build_manifest(path):
    prs = open_pptx(path)
    themes = theme_of(prs)
    for th in themes:
        th["font_availability"] = {k: font_available(v) for k, v in th.get("fonts", {}).items() if v}
    layouts = []
    anomalies = []
    for master in prs.slide_masters:
        styles = master_text_styles(master)
        for i, layout in enumerate(master.slide_layouts):
            caps = layout_caps(layout)
            phs = []
            for ph in layout.placeholders:
                try:
                    idx = ph.placeholder_format.idx
                except Exception:  # noqa: BLE001
                    idx = None
                t = ph_type_name(ph)
                l, tp, w, h = effective_geometry(ph, layout, master)
                size = None
                if t == "TITLE":
                    size = title_default_size(styles)
                elif t in BODY_TYPES or t == "SUBTITLE":
                    size = body_level_size(styles, 0)
                phs.append({
                    "idx": idx, "type": t,
                    "left_in": round(emu_to_in(l), 3) if l is not None else None,
                    "top_in": round(emu_to_in(tp), 3) if tp is not None else None,
                    "width_in": round(emu_to_in(w), 3) if w is not None else None,
                    "height_in": round(emu_to_in(h), 3) if h is not None else None,
                    "default_size_pt": size,
                })
            layout_anoms = _anomalies_for_layout(layout, caps, i)
            anomalies.extend([dict(a, layout="%s/%d" % (master.name, i)) for a in layout_anoms])
            layouts.append({
                "master": master.name or "Slide Master",
                "index": i,
                "name": layout.name or "Layout %d" % i,
                "placeholders": phs,
                "caps": caps,
                "role_scores": {r: score_layout_for_role(caps, r) for r in ROLE_ORDER},
                "anomalies": layout_anoms,
            })

    existing = []
    for i, slide in enumerate(prs.slides, 1):
        existing.append({
            "index": i,
            "layout": slide.slide_layout.name if slide.slide_layout is not None else None,
            "title": (slide.shapes.title.text_frame.text
                      if slide.shapes.title is not None else ""),
            "shape_count": len(slide.shapes),
            "has_notes": bool(slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()),
        })

    # content box = union of title/body placeholder rectangles across layouts
    boxes = []
    for lay in layouts:
        for ph in lay["placeholders"]:
            if ph["type"] in ("TITLE", "CENTER_TITLE") + BODY_TYPES and ph["width_in"]:
                boxes.append(ph)
    content_box = None
    if boxes:
        content_box = {
            "left_in": round(min(b["left_in"] for b in boxes if b["left_in"] is not None), 3),
            "top_in": round(min(b["top_in"] for b in boxes if b["top_in"] is not None), 3),
            "right_in": round(max((b["left_in"] + b["width_in"]) for b in boxes
                                  if b["left_in"] is not None and b["width_in"]), 3),
            "bottom_in": round(max((b["top_in"] + b["height_in"]) for b in boxes
                                   if b["top_in"] is not None and b["height_in"]), 3),
        }

    return {
        "template": {
            "path": os.path.abspath(path),
            "sha256": sha256_file(path),
            "slide_width_emu": prs.slide_width,
            "slide_height_emu": prs.slide_height,
            "slide_width_in": round(emu_to_in(prs.slide_width), 3),
            "slide_height_in": round(emu_to_in(prs.slide_height), 3),
            "masters": len(prs.slide_masters),
            "layouts": len(layouts),
            "sample_slides": len(prs.slides),
        },
        "themes": themes,
        "text_style_ladders_pt": {
            m.name or "Slide Master": master_text_styles(m) for m in prs.slide_masters
        },
        "readability_floors_pt": DEFAULT_FLOORS,
        "layouts": layouts,
        "suggested_role_mapping": suggest_layouts(prs),
        "anomalies": anomalies,
        "existing_slides": existing,
        "content_box_in": content_box,
    }


def summary(manifest):
    lines = []
    t = manifest["template"]
    lines.append("template: %s (%.2f x %.2f in, %d masters, %d layouts, %d sample slides)" % (
        os.path.basename(t["path"]), t["slide_width_in"], t["slide_height_in"],
        t["masters"], t["layouts"], t["sample_slides"]))
    for th in manifest["themes"]:
        if th.get("error"):
            lines.append("theme[%s]: %s" % (th["master"], th["error"]))
            continue
        lines.append("theme[%s] fonts: major=%s/%s minor=%s/%s" % (
            th["master"], th["fonts"].get("major_latin"), th["fonts"].get("major_ea"),
            th["fonts"].get("minor_latin"), th["fonts"].get("minor_ea")))
        lines.append("theme[%s] colors: %s" % (
            th["master"], ", ".join("%s=%s" % (k, v) for k, v in th["colors"].items())))
        missing = [k for k, v in (th.get("font_availability") or {}).items() if v is False]
        if missing:
            lines.append("theme[%s] MISSING FONTS: %s" % (th["master"], ", ".join(missing)))
    lines.append("role mapping:")
    for role in ROLE_ORDER:
        cands = manifest["suggested_role_mapping"].get(role) or []
        top = cands[0] if cands else None
        lines.append("  %-12s -> %s" % (role, ("%s (idx %d, score %d)" % (
            top["name"], top["index"], top["score"])) if top else "NONE"))
    if manifest["anomalies"]:
        lines.append("anomalies (%d):" % len(manifest["anomalies"]))
        for a in manifest["anomalies"][:20]:
            lines.append("  %s @ %s %s" % (a["code"], a.get("layout"), a.get("detail", "")))
    if manifest["existing_slides"]:
        lines.append("existing slides: " + "; ".join(
            "#%d[%s] %s" % (s["index"], s["layout"], (s["title"] or "")[:40])
            for s in manifest["existing_slides"][:12]))
    return "\n".join(lines)


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Template capability manifest (read-only)")
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", default=None)
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args(argv)
    if not os.path.isfile(args.template):
        print(json.dumps({"status": "error", "reason": "TEMPLATE_NOT_FOUND:%s" % args.template},
                         ensure_ascii=False))
        return 2
    try:
        manifest = build_manifest(args.template)
    except AdaptError as exc:
        print(json.dumps({"status": "error", "reason": str(exc)}, ensure_ascii=False))
        return 2
    if args.out:
        write_json(args.out, manifest)
    if not args.quiet:
        print(summary(manifest))
        if args.out:
            print("manifest written: %s" % args.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
