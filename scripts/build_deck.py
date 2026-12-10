# -*- coding: utf-8 -*-
"""Step 3: turn content_plan.json + template.pptx into deck.pptx.

    python build_deck.py --template template.pptx --plan plan.json --out out_dir --work work_dir

The model writes the plan only; every layout decision below is deterministic.
"""
import argparse
import copy
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

SAFE_ID = re.compile(r"[^A-Za-z0-9_-]+")
GAP = C.IN / 12

# role -> (preferred layout names, kinds of placeholders wanted)
ROLE_LAYOUTS = {
    "cover": (("title slide", "cover", "封面"), ("title", "subtitle")),
    "figure": (("title only", "title and content", "picture with caption", "content with caption"), ("title", "body")),
    "table": (("title only", "title and content", "content with caption"), ("title", "body")),
    "ending": (("title slide", "section header", "title only"), ("title", "body")),
}
ROLE_LAYOUTS["content"] = ROLE_LAYOUTS["table"]


def safe_id(s):
    return SAFE_ID.sub("-", str(s or "slide"))[:60] or "slide"


def ptype(ph):
    t = getattr(ph, "placeholder_format", None)
    t = getattr(t, "type", None) if t is not None else None
    return t.name if t is not None else ""


def clone_slide(prs, src, log=None):
    """Duplicate `src` (with its relationships) as a new slide at the end."""
    from pptx.util import Emu

    dst = prs.slides.add_slide(src.slide_layout)
    for shp in list(dst.shapes):
        shp._element.getparent().remove(shp._element)
    for el in list(src.shapes._spTree):
        if el.tag.endswith(("}nvGrpSpPr", "}grpSpPr")):
            continue
        el2 = copy.deepcopy(el)
        for node in el2.iter():
            for attr in list(node.attrib):
                if node.attrib[attr] in src.part.related_part_rIds:
                    node.set(attr, dst.part.relate_to(src.part.related_part(node.attrib[attr]),
                                                    node.attrib[attr] != "" and False or _reltype(src, node.attrib[attr])))
    dst.shapes._spTree.append(el2)
    if log is not None:
        log.add("build", len(prs.slides), "clone", "cloned template slide %d" % (list(prs.slides).index(src) + 1))
    return dst


def _reltype(src, rid):
    try:
        return src.part.rels[rid].reltype
    except Exception:
        return "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def set_text(shape, text, size=None, bold=None, color=None, align=None,
             font=None, bullet=None, spacing=1.0):
    """Write text into a shape; supports 'a\nb' as separate paragraphs."""
    tf = shape.text_frame
    tf.word_wrap = True
    lines = str(text if text is not None else "").split("\n")
    paras = tf.paragraphs
    while len(paras) < len(lines):
        paras = tf.paragraphs
        if len(paras) >= len(lines):
            break
        tf.add_paragraph()
        paras = tf.paragraphs
    paras = tf.paragraphs
    for i, p in enumerate(paras):
        if i >= len(lines):
            p._p.getparent().remove(p._p)
    paras = tf.paragraphs
    for i, line in enumerate(lines):
        p = tf.paragraphs[i]
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        run = p.add_run()
        run.text = line
        f = run.font
        if size is not None:
            f.size = int(size * 12700)  # Length in EMU; python-pptx reads an int as EMU
        if bold is not None:
            f.bold = bold
        if color is not None:
            f.color.rgb = C._rgb(color)
        if font:
            f.name = font
            _set_ea_font(run, font)
        p.line_spacing = spacing
        if align is not None:
            p.alignment = align
        if bullet:
            C.enable_bullet(p, color_hex=("%02X%02X%02X" % C._rgb(bullet)) if len(str(bullet)) == 7 else None)
    return tf


def _set_ea_font(run, font):
    """Also set the East-Asian / complex-script typeface so CJK runs do not fall back."""
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(C.qn(tag))
        if el is None:
            el = rPr.makeelement(C.qn(tag), {})
            latin = rPr.find(C.qn("a:latin"))
            if latin is not None:
                latin.addnext(el)
            else:
                rPr.append(el)
        el.set("typeface", font)


def add_textbox(slide, x, y, w, h, text="", size=18, bold=False, color=None,
                align=None, font=None, name=None, spacing=1.0):
    from pptx.enum.text import PP_ALIGN

    box = slide.shapes.add_textbox(x, y, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    if text:
        set_text(box, text, size=size, bold=bold, color=color, align=align or PP_ALIGN.LEFT, font=font, spacing=spacing)
    if name:
        box.name = name
    return box


def _theme_fonts(prs):
    out = {}
    try:
        master = prs.slide_masters[0]
        theme = master.part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
        root = __import__("lxml.etree", fromlist=["etree"]).fromstring(theme.blob)
        for kind in ("majorFont", "minorFont"):
            el = root.find(".//" + C.qn("a:" + kind))
            if el is not None:
                latin = el.find(C.qn("a:latin"))
                ea = el.find(C.qn("a:ea"))
                out[kind] = {"latin": latin.get("typeface") if latin is not None else None,
                             "ea": ea.get("typeface") if ea is not None else None}
    except Exception:
        pass
    return out


def _layout_names(prs):
    return [(m, l) for m in prs.slide_masters for l in m.slide_layouts]


def _pick_layout(prs, role, used):
    names, _ = ROLE_LAYOUTS.get(role, ROLE_LAYOUTS["content"])
    layouts = _layout_names(prs)
    low = [(m, l, l.name.lower()) for m, l in layouts]
    for want in names:
        for m, l, lname in low:
            if want in lname and (m, l) not in used:
                return l
    for m, l, lname in low:
        if "blank" not in lname and (m, l) not in used:
            return l
    return layouts[-1][1]


def build(template, plan_path, out_dir, work_dir, log):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.util import Inches, Pt

    plan = C.load_json(plan_path) or {}
    out, work = Path(out_dir), Path(work_dir)
    out.mkdir(parents=True, exist_ok=True)
    work.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(template))
    spec = plan.get("slides") or []
    source = (plan.get("source") or {})
    theme = _theme_fonts(prs)
    base = C.hex_color(prs.slide_masters[0].theme_color() if False else (0, 0, 0))

    # ---- accent + text colours taken from the template theme
    try:
        accent_el = None
        for el in prs.slide_masters[0].element.iter(C.qn("a:clrScheme")):
            accent_el = el
            break
        scheme = accent_el
        if scheme is not None:
            acc = scheme.find(C.qn("a:accent1"))
            srgb = acc.find(C.qn("a:srgbClr")) if acc is not None else None
            if srgb is not None:
                base = srgb.get("val", "1F4E79")
    except Exception:
        pass
    # python-pptx: theme colours live in the theme part, not the master element
    if base in ("000000", "FFFFFF") or not re.match(r"^[0-9A-Fa-f]{6}$", str(base)):
        base = _theme_accent(prs) or "1F4E79"
    accent = base
    text_dark = "1A1A1A"
    white = "FFFFFF"

    # ---- source slide templates (filled slides in the template file are reusable exemplars)
    exemplars = {}
    for i, s in enumerate(prs.slides):
        phs = [ptype(p) for p in s.placeholders]
        if "TITLE" in " ".join(phs).upper() and len(phs) >= 2:
            exemplars.setdefault("content", s)
    if prs.slides and prs.slides[0].placeholders:
        exemplars.setdefault("cover", prs.slides[0])
    first_layout = prs.slides[0].slide_layout if prs.slides else None

    # ---- base sizes from the template's own layouts (median title / body sizes)
    title_pt, body_pt = 28.0, 18.0
    for m, l in _layout_names(prs):
        for ph in l.placeholders:
            _t = getattr(ph, "placeholder_format", None)
            _t = getattr(_t, "type", None)
            name = _t.name if _t is not None else ""
            if name == "TITLE" or name == "CENTER_TITLE":
                for p in ph.text_frame.paragraphs:
                    sz = C.para_size(p, 0)
                    if sz:
                        title_pt = max(title_pt, sz)
            if name == "BODY":
                for p in ph.text_frame.paragraphs:
                    sz = C.para_size(p, 0)
                    if sz:
                        body_pt = max(body_pt, sz)
    title_ladder = C.ladder(int(title_pt), 20)
    body_ladder = C.ladder(int(body_pt), 14)
    caption_ladder = C.ladder(max(int(body_pt * 0.72), 10), 10)

    # ---- remove the exemplar slides: output starts from layouts only
    # (they are re-added by cloning when the plan asks for the template exemplar look)
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(C.qn("r:id"))
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)

    built, used = [], set()
    for idx, s in enumerate(spec, 1):
        role = s.get("role") or "content"
        title = s.get("title") or ""
        layout = _pick_layout(prs, role, used)
        used.add((layout.slide_master, layout))
        if role in ("cover", "ending") and exemplars.get(role):
            slide = clone_slide(prs, exemplars[role], log)
            used_layout = slide.slide_layout
        else:
            slide = prs.slides.add_slide(layout)
            used_layout = layout
        for tag in ("notes", ):
            if s.get(tag):
                try:
                    slide.notes_slide.notes_text_frame.text = str(s[tag])
                except Exception:
                    pass
        L = {"l": C.IN / 2, "r": prs.slide_width - C.IN / 2, "t": C.IN / 2, "b": prs.slide_height - C.IN / 2}

        # ---------------- text boxes
        for box in (s.get("text_boxes") or []):
            x = box.get("x_in")
            if x is None:
                continue
            add_textbox(slide, Inches(x), Inches(box.get("y_in", 1)), Inches(box.get("w_in", 4)),
                        Inches(box.get("h_in", 1)), box.get("text", ""), box.get("size_pt", 16),
                        box.get("bold", False), box.get("color"), font=theme_fonts.get("latin") or None)

        # ---------------- title
        title_ph = None
        for ph in slide.placeholders:
            if ptype(ph) in ("TITLE", "CENTER_TITLE"):
                title_ph = ph
                break
        if title_ph is None and title:
            title_ph = add_textbox(slide, Inches(0.5), Inches(0.35), prs.slide_width - Inches(1), Inches(0.9),
                                   size=28, bold=True, name="Title")
        if title_ph is not None and title:
            r = C.fit_shape(title_ph, title_ladder, log, "build", idx, "title")
            set_text(title_ph, title, size=r["size"], bold=True,
                     align=PP_ALIGN.LEFT if role != "cover" else PP_ALIGN.CENTER)

        # ---------------- background fill
        bg = s.get("background")
        if bg and isinstance(bg, dict) and re.match(r"^[0-9A-Fa-f]{6}$", str(bg.get("color", ""))):
            fill = slide.background.fill
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = C._rgb(bg["color"])

        # ---------------- bullets
        for grp in (s.get("bullets") or []):
            if not (grp.get("items") or []):
                continue
            ph = None
            for cand in slide.placeholders:
                if ptype(cand) == "BODY":
                    ph = cand
                    break
            if ph is None:
                ph = add_textbox(slide, L["l"], L["t"] + Inches(1.1), L["r"] - L["l"], Inches(2.5), name="Body")
            r = C.fit_shape(ph, body_ladder, log, "build", idx, "body")
            text = "\n".join("\u2022 " + str(it) for it in grp["items"])
            text = "\n".join(str(it) for it in grp["items"])
            set_text(ph, text, size=r["size"], align=PP_ALIGN.LEFT, spacing=1.1)
            for p in ph.text_frame.paragraphs:
                C.enable_bullet(p, color_hex=accent)

        # ---------------- columns
        for col in (s.get("columns") or []):
            x = col.get("x_in")
            if x is None:
                continue
            w = col.get("w_in", 3)
            y = col.get("y_in", 1.6)
            top = add_textbox(slide, Inches(x), Inches(y), Inches(w), Inches(0.45), col.get("heading", ""),
                              size=max(int(body_pt * 0.9), 14), bold=True, color=accent,
                              font=theme_fonts.get("latin") or None)
            tf = top.text_frame
            if col.get("heading"):
                tf.paragraphs[0].font.size = Pt(max(int(body_pt * 0.9), 14))
            lines = col.get("items") or [col.get("text", "")]
            body = add_textbox(slide, Inches(x), Inches(y + 0.55), Inches(w), Inches(col.get("h_in", 2.5)),
                               "\n".join(str(v) for v in lines), size=col.get("size_pt", 16),
                               align=PP_ALIGN.LEFT, spacing=1.1)
            for p in body.text_frame.paragraphs:
                if col.get("items"):
                    C.enable_bullet(p, color_hex=accent)

        # ---------------- images
        for img in (s.get("images") or []):
            path = Path(str(img.get("path", "")))
            if not path.is_file():
                log.add("build", idx, "image_missing", "image not found: %s" % path, "error")
                continue
            x, y = img.get("x_in"), img.get("y_in")
            if x is None or y is None:
                continue
            pic = slide.shapes.add_picture(str(path), Inches(x), Inches(y), Inches(img.get("w_in", 4)))
            pic.name = "Figure: %s" % img.get("id", path.stem)
            if img.get("caption"):
                cap_w = min(prs.slide_width - Inches(x) - Inches(0.2), Inches(img.get("w_in", 4)) + Inches(1.2))
                cap = add_textbox(slide, Inches(x), pic.top + pic.height + Inches(0.05), cap_w, Inches(0.45),
                                  str(img["caption"]), size=caption_ladder[0], name="Caption")
                C.fit_shape(cap, caption_ladder, log, "build", idx, "caption")
        # ---------------- conclusion strip
        if s.get("conclusion"):
            bar_h = Inches(0.62)
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, L["l"], prs.slide_height - bar_h - Inches(0.45),
                                         L["r"] - L["l"], bar_h)
            bar.fill.solid()
            bar.fill.fore_color.rgb = C._rgb(accent)
            bar.line.fill.background()
            bar.name = "Conclusion"
            tf = bar.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.12)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_text(bar, str(s["conclusion"]), size=body_ladder[-1], color=white,
                     align=PP_ALIGN.CENTER, spacing=1.0)
            C.fit_shape(bar, body_ladder, log, "build", idx, "conclusion")

        # ---------------- tables
        for t in (s.get("tables") or []):
            rows = t.get("rows")
            if not rows:
                continue
            shape = slide.shapes.add_table(len(rows), len(rows[0]), L["l"], L["t"] + Inches(1.0),
                                           L["r"] - L["l"], Inches(0.4 * len(rows)))
            tbl = shape.table
            for ri, row in enumerate(rows):
                for ci, val in enumerate(row):
                    cell = tbl.cell(ri, ci)
                    cell.text = str(val)
                    for p in cell.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(body_ladder[-1])
                            run.font.bold = (ri == 0)
                            run.font.color.rgb = C._rgb(text_dark)
                    if ri == 0:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = C._rgb(accent)
                        for run in cell.text_frame.paragraphs[0].runs:
                            run.font.color.rgb = C._rgb(white)
            if t.get("caption"):
                cap = add_textbox(slide, L["l"], shape.top + shape.height + Inches(0.05),
                                  L["r"] - L["l"], Inches(0.4), str(t["caption"]),
                                  size=caption_ladder[0], name="Caption")

        # ---------------- page number + footer
        footer = (plan.get("meta") or {}).get("footer", "")
        short = source.get("short_title") or source.get("title") or ""
        if role not in ("cover",):
            if footer or short:
                add_textbox(slide, L["l"], prs.slide_height - Inches(0.42), L["r"] - L["l"] - Inches(0.9),
                            Inches(0.28), " \\u2014 ".join(x for x in (short, footer) if x), size=10,
                            color="666666", name="Footer")
            add_page_number(slide, prs.slide_width - Inches(0.75), prs.slide_height - Inches(0.42), accent)

        slide_id = s.get("id") or ("cover" if role == "cover" else safe_id(title or role))
        slide._element.set("name", slide_id)
        built.append({"slide": idx, "id": slide_id, "role": role, "layout": used_layout.name,
                      "title": title, "shapes": len(slide.shapes)})

    deck_path = out / "deck.pptx"
    prs.save(str(deck_path))
    (work / "build_report.json").write_text(C.json.dumps(built, ensure_ascii=False, indent=2), encoding="utf-8")
    return deck_path, built


def add_page_number(slide, x, y, color_hex):
    """Insert a real slide-number field (a:fld type=slidenum), not typed digits."""
    from pptx.util import Inches

    box = slide.shapes.add_textbox(x, y, Inches(0.5), Inches(0.28))
    box.name = "PageNumber"
    tf = box.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    fld = p._p.makeelement(C.qn("a:fld"), {"id": "{%s}1" % "ABCD", "type": "slidenum"})
    rPr = p._p.makeelement(C.qn("a:rPr"), {"sz": "1000", "dirty": "0"})
    fld.append(rPr)
    t = p._p.makeelement(C.qn("a:t"), {})
    t.text = "1"
    fld.append(t)
    p._p.append(fld)


def _theme_accent(prs):
    try:
        root = __import__("lxml.etree", fromlist=["etree"]).fromstring(prs.slide_masters[0].part.theme_blob)
    except Exception:
        return None
    ns = {"a": C.NS["a"]}
    el = root.find(".//a:clrScheme/a:accent1/*", ns)
    return el.get("val") if el is not None else None
