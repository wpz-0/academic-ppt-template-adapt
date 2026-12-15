# -*- coding: utf-8 -*-
"""ppt_common.py - shared helpers for the academic PPT template-adaptation toolchain.

Design rules enforced across the toolchain:
  * never write font names or RGB colors into slides; typography inherits the
    master / layout / theme. The only explicit typography written is a font
    SIZE (the readability ladder) and, when explicitly requested, a theme
    color reference for contrast repair. Every override is reported.
  * every failure raises AdaptError with a machine-readable reason code.
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import os
import re
import subprocess
import sys
from functools import lru_cache

EMU_PER_PT = 12700.0
EMU_PER_IN = 914400.0
DEFAULT_LINS_EMU = 91440   # 0.1 in left/right inset (OOXML default)
DEFAULT_TINS_EMU = 45720   # 0.05 in top/bottom inset

DEFAULT_FLOORS = {"title": 20.0, "body": 14.0, "caption": 10.0}
FALLBACK_LEVEL_SIZES = {0: 24.0, 1: 20.0, 2: 18.0}
FALLBACK_LEVEL_SIZE_DEEP = 16.0
FALLBACK_TITLE_SIZE = 32.0
LINE_SPACING = 1.18
PARA_SPACE = 0.35

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

PH_TYPE_NAMES = {
    "TITLE": "TITLE", "CENTER_TITLE": "CENTER_TITLE", "SUBTITLE": "SUBTITLE",
    "BODY": "BODY", "OBJECT": "OBJECT", "PICTURE": "PICTURE", "CHART": "CHART",
    "TABLE": "TABLE", "MEDIA": "MEDIA", "CLIP_ART": "CLIP_ART", "DATE": "DATE",
    "FOOTER": "FOOTER", "SLIDE_NUMBER": "SLIDE_NUMBER",
}
BODY_TYPES = ("BODY", "OBJECT")
THEME_COLOR_KEYS = {
    "TEXT_1": "dk1", "BACKGROUND_1": "lt1", "TEXT_2": "dk2",
    "BACKGROUND_2": "lt2", "ACCENT_1": "accent1", "ACCENT_2": "accent2",
    "ACCENT_3": "accent3", "ACCENT_4": "accent4", "ACCENT_5": "accent5",
    "ACCENT_6": "accent6", "HYPERLINK": "hlink", "FOLLOWED_HYPERLINK": "folHlink",
}


class AdaptError(Exception):
    """Raised with a machine-readable reason code (see references/exceptions.md)."""


def force_utf8_stdout():
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None and (stream.encoding or "").lower() not in ("utf-8", "utf8"):
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def write_json(path, obj):
    d = os.path.dirname(os.path.abspath(path))
    if d:
        os.makedirs(d, exist_ok=True)
    with io.open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)


def read_json(path):
    with io.open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text):
    return hashlib.sha256((text or "").encode("utf-8")).hexdigest()


def open_pptx(path):
    try:
        from pptx import Presentation
    except ImportError as exc:  # noqa: BLE001
        raise AdaptError("MISSING_DEPENDENCY:python-pptx (pip install python-pptx)") from exc
    try:
        return Presentation(path)
    except Exception as exc:  # noqa: BLE001
        raise AdaptError("UNREADABLE_PPTX:%s:%s" % (path, type(exc).__name__)) from exc


# ---------------------------------------------------------------------------
# placeholder helpers
# ---------------------------------------------------------------------------
def ph_type_name(ph):
    try:
        t = ph.placeholder_format.type
    except Exception:  # noqa: BLE001
        return "UNKNOWN"
    if t is None:
        return "UNKNOWN"
    return PH_TYPE_NAMES.get(getattr(t, "name", str(t)), getattr(t, "name", str(t)).split(" (")[0])


def ph_is_body_like(ph):
    return ph_type_name(ph) in ("BODY", "OBJECT", "SUBTITLE", "CENTER_TITLE")


def _master_placeholder(master, idx):
    if master is None:
        return None
    for ph in master.placeholders:
        try:
            if ph.placeholder_format.idx == idx:
                return ph
        except Exception:  # noqa: BLE001
            continue
    return None


def effective_geometry(ph, layout=None, master=None):
    """(left, top, width, height) in EMU, resolving layout -> master inheritance."""
    vals = {}
    for attr in ("left", "top", "width", "height"):
        v = getattr(ph, attr, None)
        if v is None and layout is not None:
            try:
                lp = layout.placeholders.find_idx(ph.placeholder_format.idx)
            except Exception:  # noqa: BLE001
                lp = None
            if lp is not None:
                v = getattr(lp, attr, None)
        if v is None and master is not None:
            src = _master_placeholder(master, ph.placeholder_format.idx)
            v = getattr(src, attr, None) if src is not None else None
        vals[attr] = v
    return vals["left"], vals["top"], vals["width"], vals["height"]


def emu_to_pt(v):
    return None if v is None else v / EMU_PER_PT


def emu_to_in(v):
    return None if v is None else v / EMU_PER_IN


# ---------------------------------------------------------------------------
# theme extraction
# ---------------------------------------------------------------------------
def _theme_part_for_master(master):
    for rel in master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            try:
                return rel.target_part
            except Exception:  # noqa: BLE001
                continue
    return None


def _clr_val(el):
    if el is None:
        return None
    from lxml import etree
    srgb = el.find("{%s}srgbClr" % A_NS)
    if srgb is not None:
        return "#" + (srgb.get("val") or "").upper()
    sysc = el.find("{%s}sysClr" % A_NS)
    if sysc is not None:
        v = sysc.get("lastClr") or sysc.get("val")
        return ("#" + v.upper()) if v else None
    return None


def theme_of(prs):
    from lxml import etree
    themes = []
    for master in prs.slide_masters:
        part = _theme_part_for_master(master)
        info = {"master": master.name or "Slide Master", "colors": {}, "fonts": {}}
        if part is None:
            info["error"] = "NO_THEME_PART"
            themes.append(info)
            continue
        try:
            root = etree.fromstring(part.blob)
        except Exception as exc:  # noqa: BLE001
            info["error"] = "THEME_PARSE_FAILED:%s" % type(exc).__name__
            themes.append(info)
            continue
        scheme = root.find(".//{%s}clrScheme" % A_NS)
        if scheme is not None:
            for child in scheme:
                info["colors"][etree.QName(child).localname] = _clr_val(child)
        fscheme = root.find(".//{%s}fontScheme" % A_NS)
        if fscheme is not None:
            for tag in ("majorFont", "minorFont"):
                fs = fscheme.find("{%s}%s" % (A_NS, tag))
                if fs is None:
                    continue
                key = "major" if tag == "majorFont" else "minor"
                latin = fs.find("{%s}latin" % A_NS)
                ea = fs.find("{%s}ea" % A_NS)
                info["fonts"][key + "_latin"] = latin.get("typeface") if latin is not None else None
                info["fonts"][key + "_ea"] = ea.get("typeface") if ea is not None else None
        themes.append(info)
    return themes


def _lvl_sizes(style_el, max_lvl=5):
    out = []
    for lvl in range(1, max_lvl + 1):
        pr = style_el.find("{%s}lvl%dpPr" % (P_NS, lvl))
        if pr is None:
            out.append(None)
            continue
        found = None
        for defrpr in pr.findall("{%s}defRPr" % A_NS):
            sz = defrpr.get("sz")
            found = float(sz) / 100.0 if sz else None
            break
        out.append(found)
    return out


def master_text_styles(master):
    res = {}
    tx = master.element.find("{%s}txStyles" % P_NS)
    if tx is None:
        return res
    for key, tag in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
        el = tx.find("{%s}%s" % (P_NS, tag))
        if el is not None:
            res[key] = _lvl_sizes(el)
    return res


def body_level_size(master_styles, level):
    ladder = (master_styles or {}).get("body") or []
    if level < len(ladder) and ladder[level] is not None:
        return ladder[level]
    return FALLBACK_LEVEL_SIZES.get(level, FALLBACK_LEVEL_SIZE_DEEP)


def title_default_size(master_styles):
    ladder = (master_styles or {}).get("title") or []
    return ladder[0] if ladder and ladder[0] else FALLBACK_TITLE_SIZE


# ---------------------------------------------------------------------------
# font discovery + text measurement (PIL when a real font is available)
# ---------------------------------------------------------------------------
_CJK_RE = re.compile(r"[\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\u3000-\u303f\uff00-\uffef]")
_LATIN_WORD_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9\-_./%]*|\s+|.", re.S)

FONT_CANDIDATES = {
    "cjk": [
        "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf",
        "C:/Windows/Fonts/simsun.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKsc-Regular.otf",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf",
        "/System/Library/Fonts/PingFang.ttc",
    ],
    "latin": [
        "C:/Windows/Fonts/arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/System/Library/Fonts/ Helvetica.ttc",
    ],
}


def _fc_list_matches():
    out = []
    try:
        r = subprocess.run(["fc-list", ":lang=zh", "file"], capture_output=True, text=True, timeout=10)
        for line in (r.stdout or "").splitlines():
            p = line.strip().rstrip(":").strip()
            if p and os.path.isfile(p):
                out.append(p)
    except Exception:  # noqa: BLE001
        pass
    return out


@lru_cache(maxsize=1)
def discover_fonts():
    """Return {cjk: path|None, latin: path|None, source: str}. Read-only."""
    res = {"cjk": None, "latin": None, "source": "none"}
    for p in _fc_list_matches():
        low = p.lower()
        if any(k in low for k in ("noto", "wqy", "droid", "sourcehan", "cjk")):
            res["cjk"] = p
            res["source"] = "fc-list"
            break
    for key in ("cjk", "latin"):
        if res[key]:
            continue
        for p in FONT_CANDIDATES[key]:
            if os.path.isfile(p):
                res[key] = p
                res["source"] = "known-path"
                break
    return res


@lru_cache(maxsize=512)
def _pil_font(path, px):
    from PIL import ImageFont
    return ImageFont.truetype(path, px)


@lru_cache(maxsize=1)
def _installed_font_names():
    """Best-effort set of installed font family names / file stems (lowercase)."""
    names = set()
    try:
        r = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True,
                           text=True, timeout=10)
        for line in (r.stdout or "").splitlines():
            for part in line.replace(",", " ").split(":"):
                if part.strip():
                    names.add(part.strip().lower())
    except Exception:  # noqa: BLE001
        pass
    for d in ("C:/Windows/Fonts", "/usr/share/fonts", "/usr/local/share/fonts",
              "/System/Library/Fonts"):
        if not os.path.isdir(d):
            continue
        for root, dirs, files in os.walk(d):
            for f in files:
                if f.lower().endswith((".ttf", ".otf", ".ttc")):
                    names.add(os.path.splitext(f)[0].lower())
    return names


def font_available(name):
    if not name:
        return None
    n = name.strip().lower()
    installed = _installed_font_names()
    if n in installed:
        return True
    stem = n.replace(" ", "")
    return stem in installed or any(i.startswith(stem) for i in installed if len(stem) >= 3)


def text_width_pt(text, size_pt, kind="cjk"):
    """Width in pt measured with a real font when available, else heuristic."""
    if not text:
        return 0.0
    font_path = discover_fonts().get(kind) or discover_fonts().get("cjk") or discover_fonts().get("latin")
    if font_path:
        try:
            f = _pil_font(font_path, max(8, int(size_pt * 4)))
            return f.getlength(text) / 4.0
        except Exception:  # noqa: BLE001
            pass
    cjk = len(_CJK_RE.findall(text))
    ratio = cjk / max(len(text), 1)
    return len(text) * size_pt * (0.98 * ratio + 0.52 * (1 - ratio))


def wrap_lines(text, width_pt, size_pt):
    """Greedy wrap; CJK breaks per character, Latin prefers word boundaries."""
    if not text:
        return 1
    lines = 0
    for hard in str(text).split("\n"):
        if not hard:
            lines += 1
            continue
        cur = 0.0
        n = 1
        for tok in _LATIN_WORD_RE.findall(hard):
            w = text_width_pt(tok, size_pt)
            if cur + w > width_pt and cur > 0:
                n += 1
                cur = 0.0
                if tok.isspace():
                    continue
            cur += w
        lines += n
    return max(1, lines)


def estimate_text_height_pt(paras, width_emu, height_emu, master_styles=None):
    """Estimate rendered text height (pt). Explicitly an estimate; PDF is truth.

    paras: [{"level": int, "text": str, "size_pt": float|None, "space_after_pt": float|None}]
    """
    w_pt = emu_to_pt(width_emu) or 0.0
    h_pt = emu_to_pt(height_emu) or 0.0
    usable_w = max(w_pt - 2 * emu_to_pt(DEFAULT_LINS_EMU), 10.0)
    avail_h = max(h_pt - 2 * emu_to_pt(DEFAULT_TINS_EMU), 6.0)
    total = 0.0
    detail = []
    for p in paras:
        size = p.get("size_pt")
        if size is None:
            size = body_level_size(master_styles, p.get("level", 0))
        text = p.get("text", "")
        indent = 0.30 * p.get("level", 0) * size
        line_w = max(usable_w - indent, 10.0)
        lines = wrap_lines(text, line_w, size)
        para_h = lines * size * LINE_SPACING + (p.get("space_after_pt") or PARA_SPACE * size)
        total += para_h
        detail.append({"level": p.get("level", 0), "lines": lines, "size_pt": size,
                       "est_h": round(para_h, 1)})
    return round(total, 1), round(avail_h, 1), detail


def para_dicts_from_bullets(bullets, master_styles, sizes=None):
    out = []
    for b in bullets or []:
        lvl = int(b.get("level", 0))
        size = (sizes or {}).get(lvl) if sizes else None
        if size is None:
            size = body_level_size(master_styles, lvl)
        out.append({"level": lvl, "text": b.get("text", ""), "size_pt": size})
    return out


# ---------------------------------------------------------------------------
# layout capability scoring
# ---------------------------------------------------------------------------
def layout_caps(layout):
    caps = {"has_title": False, "has_center_title": False, "has_subtitle": False,
            "body_count": 0, "picture_count": 0, "has_footer": False,
            "has_slidenum": False, "has_date": False, "placeholder_count": 0}
    for ph in layout.placeholders:
        caps["placeholder_count"] += 1
        t = ph_type_name(ph)
        if t == "TITLE":
            caps["has_title"] = True
        elif t == "CENTER_TITLE":
            caps["has_center_title"] = True
        elif t == "SUBTITLE":
            caps["has_subtitle"] = True
        elif t in BODY_TYPES:
            caps["body_count"] += 1
        elif t == "PICTURE":
            caps["picture_count"] += 1
        elif t == "FOOTER":
            caps["has_footer"] = True
        elif t == "SLIDE_NUMBER":
            caps["has_slidenum"] = True
        elif t == "DATE":
            caps["has_date"] = True
    return caps


ROLE_REQUIREMENTS = {
    "title": [(lambda c: c["has_center_title"] and c["has_subtitle"], 3),
              (lambda c: c["has_title"] and c["has_subtitle"], 2),
              (lambda c: c["has_center_title"], 2),
              (lambda c: c["has_title"] and c["body_count"] >= 1, 1)],
    "section": [(lambda c: c["has_center_title"], 3),
                (lambda c: c["has_title"], 2)],
    "content": [(lambda c: c["has_title"] and c["body_count"] == 1, 3),
                (lambda c: c["has_title"] and c["body_count"] >= 1, 2),
                (lambda c: c["body_count"] >= 1, 1)],
    "two_content": [(lambda c: c["has_title"] and c["body_count"] >= 2, 3),
                    (lambda c: c["body_count"] >= 2, 2),
                    (lambda c: c["has_title"] and c["body_count"] >= 1, 1)],
    "picture": [(lambda c: c["has_title"] and c["picture_count"] >= 1 and c["body_count"] >= 1, 4),
                (lambda c: c["picture_count"] >= 1, 3),
                (lambda c: c["has_title"] and c["body_count"] >= 1, 1)],
    "closing": [(lambda c: c["has_center_title"] and c["has_subtitle"], 3),
                (lambda c: c["has_title"] and c["body_count"] >= 1, 2),
                (lambda c: c["has_title"], 1)],
}


def score_layout_for_role(caps, role):
    best = 0
    for pred, sc in ROLE_REQUIREMENTS.get(role, ROLE_REQUIREMENTS["content"]):
        if pred(caps):
            best = max(best, sc)
    return best


def suggest_layouts(prs):
    out = {}
    for master in prs.slide_masters:
        for i, layout in enumerate(master.slide_layouts):
            caps = layout_caps(layout)
            for role in ROLE_REQUIREMENTS:
                sc = score_layout_for_role(caps, role)
                if sc > 0:
                    out.setdefault(role, []).append(
                        {"master": master.name or "Slide Master", "index": i,
                         "name": layout.name or "Layout %d" % i, "score": sc})
    for role in out:
        out[role].sort(key=lambda d: -d["score"])
    return out


def resolve_layout(prs, spec, warnings):
    want = spec.get("layout")
    if want is not None:
        for master in prs.slide_masters:
            for i, layout in enumerate(master.slide_layouts):
                if want == i or (layout.name and want == layout.name):
                    return layout, "explicit"
        warnings.append("LAYOUT_NOT_FOUND:%s - fell back to role matching" % want)
    role = spec.get("role") or "content"
    sugg = suggest_layouts(prs).get(role) or []
    if not sugg:
        for master in prs.slide_masters:
            for layout in master.slide_layouts:
                if layout_caps(layout)["has_title"]:
                    warnings.append("NO_LAYOUT_FOR_ROLE:%s - used first titled layout" % role)
                    return layout, "fallback"
        warnings.append("NO_LAYOUT_FOR_ROLE:%s - used layout index 0" % role)
        return prs.slide_masters[0].slide_layouts[0], "fallback"
    top = sugg[0]
    for master in prs.slide_masters:
        layouts = master.slide_layouts
        if 0 <= top["index"] < len(layouts):
            return layouts[top["index"]], "role"
    return prs.slide_masters[0].slide_layouts[0], "fallback"


# ---------------------------------------------------------------------------
# effective typography / color (read-only audit)
# ---------------------------------------------------------------------------
def _lst_style_size(tx_body, level):
    from lxml import etree
    if tx_body is None:
        return None
    lst = tx_body.find("{%s}lstStyle" % A_NS)
    if lst is None:
        return None
    pr = lst.find("{%s}lvl%dpPr" % (A_NS, level + 1))
    if pr is None:
        return None
    for defrpr in pr.findall("{%s}defRPr" % A_NS):
        sz = defrpr.get("sz")
        return float(sz) / 100.0 if sz else None
    return None


def effective_size_pt(shape, para, run, layout, master_styles):
    if run is not None and run.font.size is not None:
        return run.font.size.pt
    if para is not None and para.font.size is not None:
        return para.font.size.pt
    lvl = para.level if para is not None else 0
    sz = _lst_style_size(shape.text_frame._txBody if shape.has_text_frame else None, lvl)
    if sz:
        return sz
    if shape.is_placeholder and layout is not None:
        try:
            lp = layout.placeholders.find_idx(shape.placeholder_format.idx)
        except Exception:  # noqa: BLE001
            lp = None
        if lp is not None:
            sz = _lst_style_size(lp.text_frame._txBody, lvl)
            if sz:
                return sz
    return body_level_size(master_styles, lvl)


def run_font_override(run):
    from pptx.oxml.ns import qn
    rpr = run._r.find(qn("a:rPr"))
    if rpr is None:
        return None
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is not None and el.get("typeface"):
            return el.get("typeface")
    return None


def run_color_override(run):
    from pptx.oxml.ns import qn
    rpr = run._r.find(qn("a:rPr"))
    if rpr is None:
        return None
    fill = rpr.find(qn("a:solidFill"))
    if fill is None:
        return None
    srgb = fill.find(qn("a:srgbClr"))
    if srgb is not None and srgb.get("val"):
        return "#" + srgb.get("val").upper()
    return None


def _hex_to_rgb(h):
    h = (h or "").lstrip("#")
    if len(h) == 6:
        try:
            return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
        except ValueError:
            return None
    return None


def _rel_lum(rgb):
    def f(c):
        c = c / 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast_ratio(c1, c2):
    r1, r2 = _hex_to_rgb(c1), _hex_to_rgb(c2)
    if not r1 or not r2:
        return None
    l1, l2 = _rel_lum(r1), _rel_lum(r2)
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def effective_text_color(run, shape, layout, master, theme_colors):
    """Best-effort effective hex color of a run (run -> shape -> theme)."""
    from pptx.dml.color import MSO_THEME_COLOR
    try:
        if run.font.color and run.font.color.type is not None:
            if run.font.color.type == 1 and run.font.color.rgb is not None:  # RGB
                return "#" + str(run.font.color.rgb)
            if run.font.color.type == 2:  # theme
                idx = run.font.color.theme_color
                key = THEME_COLOR_KEYS.get(str(idx).split(".")[-1], None)
                if key and theme_colors.get(key):
                    return theme_colors[key]
    except Exception:  # noqa: BLE001
        pass
    return theme_colors.get("dk1")


def slide_background_hex(slide, master, theme_colors):
    try:
        fill = slide.background.fill
        if fill.type is not None and fill.type == 1:  # solid
            try:
                return "#" + str(fill.fore_color.rgb)
            except Exception:  # noqa: BLE001
                pass
    except Exception:  # noqa: BLE001
        pass
    return theme_colors.get("lt1")


# ---------------------------------------------------------------------------
# slide surgery
# ---------------------------------------------------------------------------
def safe_add_slide(prs, layout):
    """Add a slide with a collision-free partname (python-pptx 1.0.2 safe)."""
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.parts.slide import SlidePart
    partname = prs.part.package.next_partname("/ppt/slides/slide%d.xml")
    slide_part = SlidePart.new(partname, prs.part.package, layout.part)
    rId = prs.part.relate_to(slide_part, RT.SLIDE)
    slide = slide_part.slide
    slide.shapes.clone_layout_placeholders(layout)
    prs.slides._sldIdLst.add_sldId(rId)
    return slide


def clear_slides(prs):
    from pptx.oxml.ns import qn
    lst = prs.slides._sldIdLst
    for sldId in list(lst):
        prs.part.drop_rel(sldId.get(qn("r:id")))
        lst.remove(sldId)


def find_placeholder(slide, want_types, prefer_idx=None, n=0):
    matches = []
    for ph in slide.placeholders:
        try:
            idx = ph.placeholder_format.idx
        except Exception:  # noqa: BLE001
            idx = None
        if prefer_idx is not None and idx == prefer_idx:
            return ph
        if ph_type_name(ph) in want_types:
            matches.append(ph)
    return matches[n] if len(matches) > n else None


def add_textbox(slide, left, top, width, height, text, size_pt=None, bold=None, align=None,
                name=None):
    from pptx.util import Pt
    tb = slide.shapes.add_textbox(left, top, width, height)
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    if size_pt:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if align is not None:
        p.alignment = align
    return tb


def add_slide_number_field(slide, left, top, width, height, size_pt, number):
    """Add a real slidenum field so PowerPoint/LibreOffice can update it."""
    from pptx.util import Pt
    from pptx.oxml.ns import qn
    from lxml import etree
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    fld = etree.SubElement(p._p, qn("a:fld"))
    fld.set("id", "{%s}" % number)
    fld.set("type", "slidenum")
    rpr = etree.SubElement(fld, qn("a:rPr"))
    rpr.set("lang", "en-US")
    if size_pt:
        rpr.set("sz", str(int(size_pt * 100)))
    t = etree.SubElement(fld, qn("a:t"))
    t.text = str(number)
    return tb


def iter_text_shapes(slide):
    for shp in slide.shapes:
        if getattr(shp, "has_text_frame", False) and shp.has_text_frame:
            yield shp


def slide_text(slide):
    parts = []
    for shp in iter_text_shapes(slide):
        parts.append(shp.text_frame.text)
    return "\n".join(parts)


def slide_title_text(slide):
    try:
        if slide.shapes.title is not None:
            return slide.shapes.title.text_frame.text
    except Exception:  # noqa: BLE001
        pass
    return ""


def picture_native_size(shape):
    try:
        img = shape.image
        return img.size  # (px_w, px_h)
    except Exception:  # noqa: BLE001
        return None


def normalize_text_for_match(text):
    t = (text or "").replace("\u00ad", "")
    t = re.sub(r"\s+", " ", t)
    t = t.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    t = t.replace("–", "-").replace("—", "-").replace("−", "-")
    return t.strip().lower()
