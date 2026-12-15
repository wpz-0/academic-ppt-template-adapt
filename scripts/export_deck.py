# -*- coding: utf-8 -*-
"""Export deck.pptx -> deck.pdf -> one PNG per slide and compare the three.

    python export_deck.py --deck deck.pptx --out out_dir [--dpi 110] [--via auto|soffice|powerpoint]

Engine order: LibreOffice (soffice) -> PowerPoint COM (Windows). Writes
<out>/deck.pdf, <out>/png/slide-NNN.png and <out>/export_report.json. If no engine
works the report says so explicitly (status "export_failed") instead of guessing.
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

PS = r"""
$ErrorActionPreference = 'Stop'
try {
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Open('%s', $true, $false, $false)
  $pres.SaveAs('%s', 32)
  $pres.SaveAs('%s', 18)
  $pres.Close()
  $app.Quit()
  Write-Output 'OK'
} catch { Write-Output ('ERR ' + $_.Exception.Message); exit 1 }
"""


def via_soffice(deck, outdir, log):
    soffice = C.find_soffice()
    if not soffice:
        log.append("LibreOffice not found")
        return None
    profile = Path(tempfile.mkdtemp(prefix="adapt_lo_"))
    cmd = [soffice, "-env:UserInstallation=" + profile.as_uri(), "--headless",
           "--convert-to", "pdf", "--outdir", str(outdir), str(deck)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=240)
    except (OSError, subprocess.SubprocessError) as e:
        log.append("LibreOffice failed to run: %s" % e)
        return None
    err = (r.stderr or "").strip()
    if err:
        log.append("LibreOffice stderr: " + err[:400])
    pdf = outdir / (deck.stem + ".pdf")
    return pdf if pdf.is_file() else None


def via_powerpoint(deck, outdir, pngdir, log):
    if os.name != "nt":
        log.append("PowerPoint COM is only available on Windows")
        return None
    try:
        import win32com.client  # noqa: F401
        have_pywin32 = True
    except ImportError:
        have_pywin32 = False
    pdf = outdir / (deck.stem + ".pdf")
    if have_pywin32:
        try:
            import win32com.client
            app = win32com.client.Dispatch("PowerPoint.Application")
            pres = app.Presentations.Open(str(deck), True, False, False)
            pres.SaveAs(str(pdf), 32)
            pres.SaveAs(str(pngdir), 18)
            pres.Close()
            app.Quit()
            if pdf.is_file():
                return pdf
        except Exception as e:
            log.append("PowerPoint COM (pywin32) failed: %s" % e)
    script = Path(tempfile.mkdtemp(prefix="adapt_pp_")) / "export.ps1"
    esc = lambda p: str(p).replace("'", "''")  # noqa: E731
    script.write_text(PS % (esc(deck), esc(pdf), esc(pngdir)), encoding="utf-8-sig")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", str(script)], capture_output=True, text=True, timeout=240)
    except (OSError, subprocess.SubprocessError) as e:
        log.append("PowerPoint COM failed to run: %s" % e)
        return None
    out = (r.stdout or "").strip()
    if not out.startswith("OK"):
        log.append("PowerPoint COM: " + (out or r.stderr.strip())[:400])
        return None
    return pdf if pdf.is_file() else None


def pptx_fonts(deck):
    import zipfile
    names = set()
    with zipfile.ZipFile(str(deck)) as z:
        for n in z.namelist():
            if re.match(r"ppt/(slides|slideLayouts|slideMasters)/.*\.xml$", n):
                xml = z.read(n).decode("utf-8", "replace")
                for m in re.finditer(r'<a:(?:latin|ea|buFont|cs) typeface="([^"]+)"', xml):
                    if m.group(1) and not m.group(1).startswith("+"):
                        names.add(m.group(1))
            elif re.match(r"ppt/theme/theme.*\.xml$", n):
                xml = z.read(n).decode("utf-8", "replace")
                for m in re.finditer(r'<a:(?:latin|ea|buFont|cs) typeface="([^"]+)"', xml):
                    if m.group(1) and not m.group(1).startswith("+"):
                        names.add(m.group(1))
    return sorted(names)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--via", default="auto", choices=["auto", "soffice", "powerpoint"])
    a = ap.parse_args()
    deck, out = Path(a.deck), Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    pngdir = out / "png"
    pngdir.mkdir(exist_ok=True)
    for old in pngdir.glob("*.png"):
        old.unlink()
    rep = {"deck": deck.name, "engine": None, "status": "export_failed", "messages": [],
           "pptx_slides": None, "pdf_pages": None, "png_count": 0}
    try:
        from pptx import Presentation
        prs = Presentation(str(deck))
        rep["pptx_slides"] = len(prs.slides)
        rep["slide_pictures"] = [sum(1 for s in sl.shapes if s.shape_type == 13) for sl in prs.slides]
        rep["slide_titles"] = [(sl.shapes.title.text_frame.text[:40] if sl.shapes.title is not None
                                and sl.shapes.title.has_text_frame else "") for sl in prs.slides]
    except Exception as e:
        rep["messages"].append("deck unreadable by python-pptx: %s" % e)
    pdf, engine = None, None
    order = ["soffice", "powerpoint"] if a.via == "auto" else [a.via]
    for cand in order:
        if cand == "soffice":
            pdf = via_soffice(deck, out, rep["messages"])
        else:
            pdf = via_powerpoint(deck, out, pngdir, rep["messages"])
        if pdf:
            engine = cand
            break
    rep["engine"] = engine
    if pdf:
        rep["pdf"] = pdf.name
        paths, used = C.pdf_to_png(pdf, pngdir, dpi=a.dpi)
        if not paths and engine == "powerpoint":       # PowerPoint exported the PNGs itself
            paths = sorted(str(p) for p in pngdir.glob("*.PNG")) + sorted(str(p) for p in pngdir.glob("*.png"))
        rep["png_count"] = len(paths)
        rep["png_engine"] = used or ("powerpoint" if paths else None)
        if used:   # the PDF was rendered by a library: drop PowerPoint's own duplicate PNGs
            for extra in pngdir.glob("*.png"):
                if str(extra) not in paths:
                    extra.unlink()
        fitz = C._fitz()
        if fitz:
            try:
                with fitz.open(str(pdf)) as doc:
                    rep["pdf_pages"] = doc.page_count
                    texts = [p.get_text("text") for p in doc]
                    imgs = [len(p.get_images()) for p in doc]
                norm = lambda s: re.sub(r"\s+", "", s)  # noqa: E731
                missing = []
                for i, title in enumerate(rep.get("slide_titles", [])):
                    key = norm(title)[:14]
                    if key and i < len(texts) and key not in norm(texts[i]):
                        missing.append({"slide": i + 1, "title": title})
                rep["titles_missing_in_pdf"] = missing
                rep["pdf_images_per_page"] = imgs
            except Exception as e:
                rep["messages"].append("PDF inspection failed: %s" % e)
        # page count must not depend on PyMuPDF being installed
        rep["pdf_pages"] = rep.get("pdf_pages") or C.pdf_page_count(pdf)
        declared = pptx_fonts(deck)
        embedded = C.pdf_fonts(pdf)
        rep["pptx_fonts"] = declared
        rep["pdf_fonts"] = embedded
        nd = [C.norm_font(x) for x in declared]
        extra = [f for f in embedded if not any(
            C.norm_font(f) == d or C.norm_font(f).startswith(d) or d.startswith(C.norm_font(f))
            for d in nd)]
        rep["pdf_fonts_not_declared_in_pptx"] = extra
        rep["declared_fonts_not_in_pdf"] = [d for d in declared if not any(
            C.norm_font(f).startswith(C.norm_font(d)) or C.norm_font(d).startswith(C.norm_font(f))
            for f in embedded)]
        rep["font_substitution_suspected"] = bool(extra) or bool(rep["declared_fonts_not_in_pdf"])
        rep["page_count_consistent"] = rep["pptx_slides"] == rep["pdf_pages"] == rep["png_count"]
        rep["status"] = "ok" if rep["page_count_consistent"] and not rep.get("titles_missing_in_pdf") \
            else "ok_with_warnings"
    C.save_json(rep, out / "export_report.json")
    print("EXPORT %s engine=%s pptx=%s pdf=%s png=%s" % (
        rep["status"].upper(), engine, rep["pptx_slides"], rep["pdf_pages"], rep["png_count"]))
    for m in rep["messages"]:
        print("  note:", m)
    for k in ("titles_missing_in_pdf", "pdf_fonts_not_declared_in_pptx", "declared_fonts_not_in_pdf"):
        if rep.get(k):
            print("  %s: %s" % (k, rep[k]))


if __name__ == "__main__":
    main()
