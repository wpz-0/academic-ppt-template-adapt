# -*- coding: utf-8 -*-
"""Shared helpers for academic-ppt-adapt.

Requires python-pptx + stdlib. PyMuPDF / poppler / LibreOffice are optional and
probed at run time. No function here raises on a missing optional dependency.
"""
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

IN = 914400          # EMU per inch
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def qn(tag):
    """'a:t' -> '{drawingml-ns}t'."""
    prefix, local = tag.split(":")
    return "{%s}%s" % (NS[prefix], local)


# ---------------------------------------------------------------- io helpers

def in_(v):
    """EMU -> inches."""
    return v / IN


def load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def save_json(obj, path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def read_text(path):
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        return f.read()


class ChangeLog(object):
    """Append-only record of every layout decision (the per-page deviation record)."""

    def __init__(self, path=None):
        self.path = Path(path) if path else None
        self.items = []

    def add(self, step, slide, action, detail, severity="info"):
        self.items.append({
            "time": time.strftime("%H:%M:%S"),
            "step": step,
            "slide": slide,
            "action": action,
            "detail": detail,
            "severity": severity,
        })
        return self.items[-1]

    def save(self, path=None):
        target = Path(path) if path else self.path
        if target:
            save_json(self.items, target)


# ---------------------------------------------------------------- text metrics

def is_cjk(ch):
    return ord(ch) >= 0x2E80


def _char_em(ch):
    if is_cjk(ch) or ch in "“”‘’—…":
        return 1.0
    if ch == " ":
        return 0.28
    if ch in "iljtfrI.,:;'|!()[]{}/\\`":
        return 0.31
    if ch in "mwMW@%":
        return 0.84
    if ch.isupper() or ch.isdigit():
        return 0.60
    return 0.52


def text_em(text):
    return sum(_char_em(c) for c in text)


def _tokens(text):
    out, buf = [], ""
    for ch in text:
        if is_cjk(ch):
            if buf:
                out.append(buf)
                buf = ""
            out.append(ch)
        elif ch == " ":
            if buf:
                out.append(buf)
                buf = ""
            out.append(" ")
        else:
            buf += ch
    if buf:
        out.append(buf)
    return out


def count_lines(text, width_em):
    """Greedy wrap count; CJK breaks anywhere, Latin on spaces."""
    total = 0
    for seg in str(text).split("\n"):
        if not seg:
            total += 1
            continue
        lines, cur = 1, 0.0
        for tok in _tokens(seg):
            w = text_em(tok)
            if tok == " " and cur + w > width_em:
                continue
            if cur + w > width_em and cur > 0:
                lines += 1
                cur = 0.0
                if tok == " ":
                    continue
            cur += w
        total += lines
    return total


def _spans(p):
    """(run element, text) for a:r runs and a:fld fields (page numbers)."""
    out = [(r._r, r.text) for r in p.runs]
    for f in p._p.findall(qn("a:fld")):
        el = f.find(qn("a:t"))
        out.append((f, el.text if el is not None else ""))
    return out


def para_size(p, default_pt):
    for el, _ in _spans(p):
        rPr = el.find(qn("a:rPr"))
        if rPr is not None and rPr.get("sz"):
            return int(rPr.get("sz")) / 100.0
    end = p._p.find(qn("a:endParaRPr"))
    if end is not None and end.get("sz"):
        return int(end.get("sz")) / 100.0
    return default_pt


def frame_need_pt(tf, width_pt, default_pt=18.0):
    """Estimated rendered height of a text frame in points (conservative)."""
    total = 0.0
    for p in tf.paragraphs:
        size = para_size(p, default_pt)
        pPr = p._p.find(qn("a:pPr"))
        marL = int(pPr.get("marL", "0")) / 12700.0 if pPr is not None else 0.0
        text = "".join(txt for _, txt in _spans(p))
        lines = count_lines(text, max(width_pt - marL, 12.0) / size)
        ls = p.line_spacing
        factor = (ls * 1.2) if isinstance(ls, float) else 1.22   # Latin line box
        if any(is_cjk(c) for c in text):
            factor = max(factor, 1.33)                           # CJK fonts are taller
        sb = p.space_before.pt if p.space_before is not None else 0.0
        sa = p.space_after.pt if p.space_after is not None else 0.0
        total += lines * size * factor + sb + sa
    return total * 1.03


def set_frame_size(tf, size_pt):
    """Give every run/field + endParaRPr an explicit size so nothing is inherited silently."""
    sz = str(int(round(size_pt * 100)))
    for p in tf.paragraphs:
        for el, _ in _spans(p):
            rPr = el.find(qn("a:rPr"))
            if rPr is None:
                rPr = el.makeelement(qn("a:rPr"), {})
                el.insert(0, rPr)
            rPr.set("sz", sz)
        end = p._p.find(qn("a:endParaRPr"))
        if end is None:
            end = p._p.makeelement(qn("a:endParaRPr"), {})
            p._p.append(end)
        end.set("sz", sz)


def fit_shape(shape, ladder, log=None, step="build", slide=None, role="body"):
    """Apply the largest size in `ladder` that fits; never below the last one.

    Returns dict(size, fits, need_pt, avail_pt).
    """
    tf = shape.text_frame
    width_pt = in_(shape.width - tf.margin_left - tf.margin_right) * 72
    avail_pt = in_(shape.height - tf.margin_top - tf.margin_bottom) * 72
    chosen, need = ladder[-1], None
    for size in ladder:
        set_frame_size(tf, size)
        need = frame_need_pt(tf, width_pt, size)
        chosen = size
        if need <= avail_pt:
            break
    fits = need <= avail_pt
    if log is not None and (not fits or chosen != ladder[0]):
        log.add(step, slide, "font_fit",
                "%s: %.0fpt -> %.0fpt (need %.0fpt, have %.0fpt)" % (
                    role, ladder[0], chosen, need, avail_pt),
                "warning" if not fits else "info")
    return {"size": chosen, "fits": fits, "need_pt": round(need, 1),
            "avail_pt": round(avail_pt, 1)}


def ladder(start, floor, ratios=(1.0, 0.9, 0.8, 0.7, 0.62)):
    out = []
    for r in ratios:
        v = int(round(start * r))
        if v >= floor and v not in out:
            out.append(v)
    if floor not in out:
        out.append(floor)
    return out


def enable_bullet(p, char="\u2022", indent_emu=228600, color_hex=None):
    """Explicit bullet for plain text boxes (placeholders inherit their list style)."""
    pPr = p._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buFont", "a:buClr"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    pPr.set("marL", str(indent_emu))
    pPr.set("indent", str(-indent_emu))
    anchor = None
    for tag in ("a:tabLst", "a:defRPr", "a:extLst"):
        anchor = pPr.find(qn(tag))
        if anchor is not None:
            break
    new = []
    if color_hex:
        clr = pPr.makeelement(qn("a:buClr"), {})
        srgb = clr.makeelement(qn("a:srgbClr"), {"val": color_hex})
        clr.append(srgb)
        new.append(clr)
    new.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
    new.append(pPr.makeelement(qn("a:buChar"), {"char": char}))
    for el in new:
        if anchor is not None:
            anchor.addprevious(el)
        else:
            pPr.append(el)


# ---------------------------------------------------------------- colours

def _rgb(hex_color):
    h = hex_color.lstrip("#")[-6:]
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def hex_color(rgb):
    return "%02X%02X%02X" % rgb


def luminance(hex_color):
    out = []
    for c in _rgb(hex_color):
        c = c / 255.0
        out.append(c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4)
    return 0.2126 * out[0] + 0.7152 * out[1] + 0.0722 * out[2]


def contrast(a, b):
    la, lb = luminance(a), luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def readable_text_on(bg_hex, prefer_hex, minimum=4.5):
    """Return a text colour with enough contrast on bg_hex, preferring prefer_hex."""
    if contrast(prefer_hex, bg_hex) >= minimum:
        return prefer_hex
    if contrast("000000", bg_hex) >= contrast("FFFFFF", bg_hex):
        return "000000"
    return "FFFFFF"


def darken_until(hex_in, bg_hex, minimum=4.5):
    """Darken an accent colour until it is readable on bg (keeps the hue family)."""
    if contrast(hex_in, bg_hex) >= minimum:
        return hex_in
    r, g, b = _rgb(hex_in)
    for _ in range(12):
        r, g, b = int(r * 0.82), int(g * 0.82), int(b * 0.82)
        cand = hex_color((r, g, b))
        if contrast(cand, bg_hex) >= minimum:
            return cand
    return "000000"


# ---------------------------------------------------------------- fonts

CJK_SANS = ["Noto Sans CJK SC", "Source Han Sans SC", "Source Han Sans CN", "思源黑体",
            "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Microsoft YaHei", "微软雅黑",
            "PingFang SC", "Noto Sans SC", "SimHei", "黑体", "Droid Sans Fallback"]
CJK_SERIF = ["Noto Serif CJK SC", "Source Han Serif SC", "Source Han Serif CN",
             "SimSun", "宋体", "Songti SC", "Noto Serif SC", "AR PL UMing CN"]
LATIN_SANS = ["Liberation Sans", "DejaVu Sans", "Arial", "Carlito", "Open Sans", "Roboto"]
LATIN_SERIF = ["Liberation Serif", "DejaVu Serif", "Times New Roman", "Caladea"]
ALIAS = {
    "arial": "Liberation Sans", "helvetica": "Liberation Sans",
    "timesnewroman": "Liberation Serif", "times": "Liberation Serif",
    "couriernew": "Liberation Mono", "calibri": "Carlito", "cambria": "Caladea",
}
SERIF_HINT = ("宋", "song", "simsun", "ming", "serif", "times", "kaiti", "楷")


def norm_font(name):
    return re.sub(r"[\s\-_]", "", (name or "")).lower()


def _registry_fonts():
    fams = set()
    try:
        import winreg
    except ImportError:
        return fams
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(root, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as k:
                i = 0
                while True:
                    try:
                        name, _, _ = winreg.EnumValue(k, i)
                    except OSError:
                        break
                    fams.add(re.sub(r"\s*\([^)]*\)\s*$", "", name).strip().lower())
                    i += 1
        except OSError:
            pass
    return fams


_FONT_CACHE = {"done": False, "fams": set()}


def installed_font_families():
    """Best-effort discovery: fc-list -> Windows registry -> matplotlib."""
    if _FONT_CACHE["done"]:
        return _FONT_CACHE["fams"]
    fams = set()
    if shutil.which("fc-list"):
        try:
            r = subprocess.run(["fc-list", ":", "family"], capture_output=True,
                               text=True, timeout=40)
            for line in r.stdout.splitlines():
                for name in line.split(","):
                    if name.strip():
                        fams.add(name.strip().lower())
        except (OSError, subprocess.SubprocessError):
            pass
    if not fams and platform.system() == "Windows":
        fams = _registry_fonts()
    if not fams:
        try:
            from matplotlib import font_manager
            fams = {f.name.lower() for f in font_manager.fontManager.ttflist}
        except Exception:
            pass
    _FONT_CACHE.update(done=True, fams=fams)
    return fams


def font_installed(name):
    fams = installed_font_families()
    if not fams:
        return None  # unknown: discovery unavailable
    want = norm_font(name)
    if not want:
        return True  # theme default
    for f in fams:
        if norm_font(f) == want or norm_font(f).startswith(want):
            return True
    return False


def cjk_font_installed():
    """True/False when discovery works, None when the font list is unknown."""
    fams = installed_font_families()
    if not fams:
        return None
    return any(_looks_cjk(f) for f in fams)


def _looks_cjk(name):
    low = (name or "").lower()
    return any(is_cjk(c) for c in name) or any(
        k in low for k in ("yahei", "simhei", "simsun", "song", "hei", "kai", "fang",
                           "cjk", "han", "noto sans sc", "noto serif sc", "wenquanyi",
                           "dengxian", "pingfang", "source han", "思源", "微软", "宋", "黑"))


def pick_fallback(missing, installed):
    """Choose an installed replacement for a missing typeface (None if unknown)."""
    if not installed:
        return None
    alias = ALIAS.get(norm_font(missing))
    low = (missing or "").lower()
    serif = any(k in low for k in SERIF_HINT)
    if _looks_cjk(missing):
        order = (CJK_SERIF if serif else CJK_SANS) + CJK_SANS
    else:
        order = ([alias] if alias else []) + (LATIN_SERIF if serif else LATIN_SANS)
    for cand in order:
        if font_installed(cand):
            return cand
    # last resort: any installed family in the right script class
    for fam in sorted(installed):
        if _looks_cjk(fam) or not _looks_cjk(missing):
            return fam
    return None


# ---------------------------------------------------------------- external tools

def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/usr/bin/soffice", "/opt/libreoffice/program/soffice",
              "/snap/bin/libreoffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


def _fitz():
    try:
        import pymupdf  # PyMuPDF >= 1.24
        return pymupdf
    except ImportError:
        pass
    try:
        import fitz  # older PyMuPDF
        return fitz
    except ImportError:
        return None


def pdf_pages_text(pdf):
    """List of per-page text (PyMuPDF, pdftotext, pypdf; [] if none is available)."""
    fitz = _fitz()
    if fitz:
        try:
            with fitz.open(str(pdf)) as doc:
                return [p.get_text("text") for p in doc]
        except Exception:
            pass
    if shutil.which("pdftotext"):
        r = subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True)
        return r.stdout.decode("utf-8", "replace").split("\f")
    try:
        import pypdf  # pure Python, optional
        with open(str(pdf), "rb") as fh:
            return [(p.extract_text() or "") for p in pypdf.PdfReader(fh).pages]
    except Exception:
        pass
    return []


def pdf_page_count(pdf):
    """Number of pages: PyMuPDF -> pypdf -> '/Type /Page' scan (None when unknown)."""
    fitz = _fitz()
    if fitz:
        try:
            with fitz.open(str(pdf)) as doc:
                return doc.page_count
        except Exception:
            pass
    try:
        import pypdf  # pure Python, optional
        with open(str(pdf), "rb") as fh:
            return len(pypdf.PdfReader(fh).pages)
    except Exception:
        pass
    try:
        return len(re.findall(rb"/Type\s*/Page(?![sA-Za-z])", Path(pdf).read_bytes()))
    except OSError:
        return None


def pdf_to_png(pdf, outdir, dpi=110):
    """Render every page to PNG. Returns (list of paths, engine or None)."""
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    fitz = _fitz()
    if fitz:
        try:
            paths = []
            with fitz.open(str(pdf)) as doc:
                for i, page in enumerate(doc):
                    p = outdir / ("slide-%03d.png" % (i + 1))
                    page.get_pixmap(dpi=dpi).save(str(p))
                    paths.append(str(p))
            return paths, "pymupdf"
        except Exception:
            pass
    import glob
    for name, args in (
        ("pdftoppm", ["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(outdir / "page")]),
        ("mutool", ["mutool", "draw", "-r", str(dpi), "-o", str(outdir / "page-%03d.png"), str(pdf)]),
        ("gs", ["gs", "-q", "-dNOPAUSE", "-dBATCH", "-sDEVICE=png16m", "-r" + str(dpi),
                    "-sOutputFile=" + str(outdir / "page-%03d.png"), str(pdf)])):
        tool = shutil.which(args[0])
        if not tool:
            continue
        try:
            subprocess.run([tool] + args[1:], capture_output=True, timeout=300)
        except (OSError, subprocess.SubprocessError):
            continue
        paths = sorted(glob.glob(str(outdir / "page*.png")))
        if paths:
            return _name_pages(paths, outdir), name
    try:
        import pypdfium2  # optional wheel, no external tools needed
        pages = []
        with pypdfium2.PdfDocument(str(pdf)) as doc:
            for i, page in enumerate(doc):
                p = outdir / ("slide-%03d.png" % (i + 1))
                page.render(scale=dpi / 72.0).to_pil().save(str(p))
                pages.append(str(p))
        return pages, "pypdfium2"
    except Exception:
        pass
    return [], None


def _name_pages(paths, outdir):
    """pdftoppm / mutool / gs names vary with the page count: make them slide-NNN.png."""
    out = []
    for i, p in enumerate(paths, 1):
        t = outdir / ("slide-%03d.png" % i)
        if Path(p) != t:
            Path(p).replace(t)
        out.append(str(t))
    return out


def pdf_fonts(pdf):
    """Fonts embedded in the PDF: list of base font names."""
    fitz = _fitz()
    names = set()
    if fitz:
        try:
            with fitz.open(str(pdf)) as doc:
                for page in doc:
                    for f in page.get_fonts(full=True):
                        names.add(re.sub(r"^[A-Z]{6}\+", "", str(f[3])))
        except Exception:
            pass
    elif shutil.which("pdffonts"):
        r = subprocess.run(["pdffonts", str(pdf)], capture_output=True, text=True)
        for line in r.stdout.splitlines()[2:]:
            parts = line.split()
            if parts:
                names.add(parts[0])
    return sorted(names)
