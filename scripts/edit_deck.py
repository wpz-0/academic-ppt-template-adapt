#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""edit_deck.py - adapt an EXISTING deck while preserving untouched slides.

Use this when the case provides a starting deck that must be edited rather than
rebuilt. Operations are applied explicitly and every change is logged with a
before/after text hash, so the untouched slides can be proven untouched.

Plan JSON:
{
  "case_id": "...",
  "operations": [
    {"op": "replace_slide", "index": 2, "page": { ...outline page... }},
    {"op": "insert_after",  "index": 2, "page": { ...outline page... }},
    {"op": "insert_before", "index": 0, "page": { ...outline page... }},
    {"op": "delete_slide",  "index": 5},
    {"op": "set_layout",    "index": 3, "layout": "Title and Content"},
    {"op": "update_text",   "index": 3, "shape": "Title 1", "text": "..."},
    {"op": "replace_picture","index": 4, "shape": "Picture 2", "path": "fig.png"},
    {"op": "move",          "from": 3, "to": 1}
  ]
}

Usage:
    python edit_deck.py --deck in.pptx --plan edits.json --out out.pptx \
        [--report edit_report.json] [--floor-body 14]

Exit codes: 0 ok/partial, 2 bad input.
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import (  # noqa: E402
    DEFAULT_FLOORS, force_utf8_stdout, master_text_styles, open_pptx, ph_type_name,
    sha256_file, sha256_text, slide_text, slide_title_text, write_json,
)
from build_deck import build_page, normalize_role, _add_furniture  # noqa: E402


def _sld_ids(prs):
    return list(prs.slides._sldIdLst)


def _slide_at(prs, index):
    return prs.slides[index]


def _drop_slide(prs, index):
    from pptx.oxml.ns import qn
    lst = prs.slides._sldIdLst
    sldId = list(lst)[index]
    prs.part.drop_rel(sldId.get(qn("r:id")))
    lst.remove(sldId)


def _move_slide(prs, old_index, new_index):
    lst = prs.slides._sldIdLst
    ids = list(lst)
    sldId = ids[old_index]
    lst.remove(sldId)
    ids = list(lst)
    lst.insert(new_index if new_index <= len(ids) else len(ids), sldId)


def _inventory(prs):
    out = []
    for i, slide in enumerate(prs.slides, 1):
        out.append({"index": i, "layout": slide.slide_layout.name if slide.slide_layout else None,
                    "title": slide_title_text(slide), "text_sha256": sha256_text(slide_text(slide)),
                    "shapes": len(slide.shapes)})
    return out


def _find_shape(slide, spec):
    if spec is None:
        return None
    if isinstance(spec, int):
        return slide.shapes[spec]
    for shp in slide.shapes:
        if shp.name == spec:
            return shp
    return None


def _copy_text(src, dst):
    """Copy title/body/notes text from src slide to dst slide (plain text only)."""
    mapping = []
    try:
        if src.shapes.title is not None and dst.shapes.title is not None:
            dst.shapes.title.text_frame.text = src.shapes.title.text_frame.text
            mapping.append("title")
    except Exception:  # noqa: BLE001
        pass
    src_bodies = [p for p in src.placeholders if ph_type_name(p) in ("BODY", "OBJECT")]
    dst_bodies = [p for p in dst.placeholders if ph_type_name(p) in ("BODY", "OBJECT")]
    for a, b in zip(src_bodies, dst_bodies):
        b.text_frame.text = a.text_frame.text
        mapping.append("body")
    try:
        if src.has_notes_slide:
            dst.notes_slide.notes_text_frame.text = src.notes_slide.notes_text_frame.text
            mapping.append("notes")
    except Exception:  # noqa: BLE001
        pass
    return mapping


def main(argv=None):
    force_utf8_stdout()
    from types import SimpleNamespace
    from pptx.util import Inches, Pt
    ap = argparse.ArgumentParser(description="Edit an existing deck with a change log")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--report", default=None)
    ap.add_argument("--floor-body", type=float, default=DEFAULT_FLOORS["body"])
    args = ap.parse_args(argv)
    if not os.path.isfile(args.deck) or not os.path.isfile(args.plan):
        print(json.dumps({"status": "error", "reason": "INPUT_NOT_FOUND"}, ensure_ascii=False))
        return 2
    prs = open_pptx(args.deck)
    with open(args.plan, "r", encoding="utf-8") as fh:
        plan = json.load(fh)
    ops = plan.get("operations") or []
    floors = dict(DEFAULT_FLOORS)
    floors["body"] = args.floor_body
    report = {"case_id": plan.get("case_id"), "deck_in": os.path.abspath(args.deck),
              "deck_in_sha256": sha256_file(args.deck), "operations": [],
              "before": _inventory(prs), "warnings": [], "adaptations": [],
              "layout_usage": [], "slides": [], "figure_status": []}
    opts = SimpleNamespace(footer=None, no_footer=False, fix_contrast=False)
    master_styles = master_text_styles(prs.slide_masters[0])

    # 1) in-place text / picture / layout operations (indices refer to the input deck)
    for op in ops:
        kind = op.get("op")
        idx = op.get("index")
        rec = {"op": kind, "index": idx, "status": "applied", "detail": {}}
        try:
            if kind == "update_text":
                slide = _slide_at(prs, idx)
                shp = _find_shape(slide, op.get("shape"))
                before = shp.text_frame.text if shp is not None else None
                if shp is None or not shp.has_text_frame:
                    rec["status"] = "failed"
                    rec["detail"]["reason"] = "SHAPE_NOT_FOUND"
                else:
                    shp.text_frame.text = op.get("text", "")
                    rec["detail"] = {"shape": shp.name, "before_sha256": sha256_text(before),
                                     "after_sha256": sha256_text(shp.text_frame.text)}
            elif kind == "replace_picture":
                slide = _slide_at(prs, idx)
                shp = _find_shape(slide, op.get("shape"))
                if shp is None or not os.path.isfile(op.get("path", "")):
                    rec["status"] = "failed"
                    rec["detail"]["reason"] = "SHAPE_OR_FILE_NOT_FOUND"
                else:
                    from PIL import Image
                    left, top, width, height = shp.left, shp.top, shp.width, shp.height
                    with Image.open(op["path"]) as im:
                        nw, nh = im.size
                    scale = min(width / nw, height / nh)
                    w, h = int(nw * scale), int(nh * scale)
                    left = left + (width - w) // 2
                    top = top + (height - h) // 2
                    shp._element.getparent().remove(shp._element)
                    pic = slide.shapes.add_picture(op["path"], left, top, width=w, height=h)
                    rec["detail"] = {"new_shape": pic.name, "path": op["path"],
                                     "aspect_strategy": "fit into original box"}
            elif kind == "set_layout":
                slide = _slide_at(prs, idx)
                layout = None
                for m in prs.slide_masters:
                    for lay in m.slide_layouts:
                        if lay.name == op.get("layout"):
                            layout = lay
                if layout is None:
                    rec["status"] = "failed"
                    rec["detail"]["reason"] = "LAYOUT_NOT_FOUND"
                else:
                    from ppt_common import safe_add_slide
                    new = safe_add_slide(prs, layout)
                    mapping = _copy_text(slide, new)
                    new_index = len(prs.slides) - 1
                    _drop_slide(prs, idx)
                    _move_slide(prs, new_index - 1, idx)
                    rec["detail"] = {"layout": layout.name, "copied": mapping,
                                     "note": "rebuilt slide; free shapes are not copied"}
            elif kind in ("replace_slide", "insert_after", "insert_before", "delete_slide", "move"):
                rec["status"] = "deferred"
            else:
                rec["status"] = "failed"
                rec["detail"]["reason"] = "UNKNOWN_OP:%s" % kind
        except Exception as exc:  # noqa: BLE001
            rec["status"] = "failed"
            rec["detail"]["reason"] = "%s:%s" % (type(exc).__name__, exc)
        report["operations"].append(rec)

    # 2) deletions, descending so indices stay valid
    deletes = sorted([op for op in ops if op.get("op") == "delete_slide"],
                     key=lambda o: -(o.get("index", 0)))
    for op in deletes:
        idx = op.get("index")
        if 0 <= idx < len(prs.slides):
            _drop_slide(prs, idx)
            report["operations"].append({"op": "delete_slide", "index": idx, "status": "applied"})
        else:
            report["operations"].append({"op": "delete_slide", "index": idx, "status": "failed",
                                         "detail": {"reason": "INDEX_OUT_OF_RANGE"}})

    # 3) rebuilds / inserts (process descending to keep earlier indices valid)
    builds = sorted([o for o in ops if o.get("op") in ("replace_slide", "insert_after", "insert_before")],
                    key=lambda o: -(o.get("index", 0)))
    for op in builds:
        idx = op.get("index", 0)
        kind = op["op"]
        if kind == "replace_slide" and not (0 <= idx < len(prs.slides)):
            report["operations"].append({"op": kind, "index": idx, "status": "failed",
                                         "detail": {"reason": "INDEX_OUT_OF_RANGE"}})
            continue
        try:
            rep = build_page(prs, op["page"], master_styles, floors, report, opts)
            rep["slide_no"] = len(prs.slides)
            _add_furniture(prs, prs.slides[len(prs.slides) - 1], op["page"], rep["slide_no"],
                           len(prs.slides), opts, floors, report)
            new_index = len(prs.slides) - 1
            if kind == "replace_slide":
                _drop_slide(prs, idx)
                new_index -= 1
                _move_slide(prs, new_index, idx)
            elif kind == "insert_after":
                _move_slide(prs, new_index, idx + 1)
            elif kind == "insert_before":
                _move_slide(prs, new_index, idx)
            report["operations"].append({"op": kind, "index": idx, "status": "applied",
                                         "detail": {"page_no": op["page"].get("page_no"),
                                                    "layout": rep.get("layout")}})
            report["slides"].append(rep)
        except Exception as exc:  # noqa: BLE001
            report["operations"].append({"op": kind, "index": idx, "status": "failed",
                                         "detail": {"reason": "%s:%s" % (type(exc).__name__, exc)}})

    # 4) explicit moves
    for op in [o for o in ops if o.get("op") == "move"]:
        try:
            _move_slide(prs, op["from"], op["to"])
            report["operations"].append({"op": "move", "from": op["from"], "to": op["to"],
                                         "status": "applied"})
        except Exception as exc:  # noqa: BLE001
            report["operations"].append({"op": "move", "status": "failed",
                                         "detail": {"reason": str(exc)}})

    # 5) preservation proof: every untouched slide keeps its text hash
    touched = {(o.get("index", -1) + 1) for o in ops if o.get("op") in
               ("replace_slide", "delete_slide", "update_text", "set_layout", "replace_picture")}
    after = _inventory(prs)
    preserved, changed = [], []
    for a in report["before"]:
        if a["index"] in touched:
            continue
        match = [b for b in after if b["text_sha256"] == a["text_sha256"]]
        (preserved if match else changed).append(a["index"])
    report["preservation"] = {"untouched_checked": len(preserved) + len(changed),
                              "preserved": preserved, "changed_unexpectedly": changed}
    report["after"] = after
    report["slide_count"] = len(prs.slides)
    report["status"] = "partial" if (any(o["status"] == "failed" for o in report["operations"])
                                     or changed) else "ok"
    try:
        d = os.path.dirname(os.path.abspath(args.out))
        if d:
            os.makedirs(d, exist_ok=True)
        prs.save(args.out)
    except Exception as exc:  # noqa: BLE001
        print(json.dumps({"status": "failed", "reason": "SAVE_FAILED:%s" % type(exc).__name__},
                         ensure_ascii=False))
        return 2
    if args.report:
        write_json(args.report, report)
    print(json.dumps({"status": report["status"], "out": os.path.abspath(args.out),
                      "slide_count": report["slide_count"],
                      "preservation": report["preservation"],
                      "failed_ops": [o for o in report["operations"] if o["status"] == "failed"]},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
