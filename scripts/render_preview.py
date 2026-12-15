#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""render_preview.py - render the deck to PDF + per-page PNG + contact sheet.

Usage:
    python render_preview.py --pptx deck.pptx --outdir previews [--dpi 110] \
        [--report render_report.json]

Finds LibreOffice (soffice) in PATH or the usual install locations, converts
to PDF, rasterizes with pdftoppm (or PyMuPDF), measures ink per page, records
PDF fonts (pdffonts) and builds a labelled contact sheet. If LibreOffice is
absent the script exits 3 and records an honest render_gap - the pptx is
still a valid deliverable, but the missing preview must be reported.

Exit codes: 0 ok, 2 bad input, 3 renderer unavailable / conversion failed.
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, sha256_file, write_json  # noqa: E402
from contact_sheet import make_sheet  # noqa: E402

SOFFICE_CANDIDATES = [
    "soffice", "libreoffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice", "/usr/bin/libreoffice", "/opt/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
]


def find_soffice():
    for c in SOFFICE_CANDIDATES:
        p = shutil.which(c) if not os.path.isabs(c) else (c if os.path.isfile(c) else None)
        if p:
            return p
    return None


def _pdf_to_pngs(pdf, outdir, dpi):
    os.makedirs(outdir, exist_ok=True)
    prefix = os.path.join(outdir, "slide")
    r = subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, prefix], capture_output=True)
    if r.returncode == 0:
        return sorted(glob.glob(prefix + "*.png")), "pdftoppm"
    try:
        import fitz
        doc = fitz.open(pdf)
        outs = []
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi)
            p = os.path.join(outdir, "slide-%02d.png" % i)
            pix.save(p)
            outs.append(p)
        doc.close()
        return outs, "pymupdf"
    except Exception:  # noqa: BLE001
        return [], "none"


def _ink_ratio(path):
    from PIL import Image
    with Image.open(path) as im:
        im = im.convert("L")
        im.thumbnail((400, 400))
        hist = im.histogram()
        total = sum(hist)
        return sum(hist[:245]) / total if total else None


def _fonts(pdf):
    out = []
    try:
        r = subprocess.run(["pdffonts", pdf], capture_output=True, text=True, timeout=30)
        for line in (r.stdout or "").splitlines()[2:]:
            parts = line.split()
            if len(parts) >= 5:
                out.append({"name": parts[0], "type": parts[1],
                            "embedded": parts[3].lower() == "yes"})
    except Exception:  # noqa: BLE001
        pass
    return out


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Render deck to PDF/PNG + contact sheet")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--report", default=None)
    ap.add_argument("--timeout", type=int, default=180)
    args = ap.parse_args(argv)
    if not os.path.isfile(args.pptx):
        print(json.dumps({"status": "error", "reason": "PPTX_NOT_FOUND:%s" % args.pptx},
                         ensure_ascii=False))
        return 2
    soffice = find_soffice()
    report = {"pptx": os.path.abspath(args.pptx), "sha256": sha256_file(args.pptx),
              "renderer": soffice, "dpi": args.dpi, "status": "unavailable",
              "render_gap": None, "pdf": None, "pngs": [], "blank_pages": [],
              "fonts": [], "elapsed_s": None}
    if not soffice:
        report["render_gap"] = ("LibreOffice not found; PDF/PNG preview not produced. "
                                "The pptx is still editable; report this gap honestly.")
        if args.report:
            write_json(args.report, report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 3
    t0 = time.time()
    outdir = os.path.abspath(args.outdir)
    os.makedirs(outdir, exist_ok=True)
    cmd = [soffice, "--headless", "--norestore", "--convert-to", "pdf",
           "--outdir", outdir, os.path.abspath(args.pptx)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=args.timeout)
    except subprocess.TimeoutExpired:
        report["render_gap"] = "LibreOffice conversion timed out after %ss" % args.timeout
        if args.report:
            write_json(args.report, report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 3
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(args.pptx))[0] + ".pdf")
    if r.returncode != 0 or not os.path.isfile(pdf):
        report["render_gap"] = "LibreOffice conversion failed: %s" % (r.stderr or r.stdout)[-300:]
        if args.report:
            write_json(args.report, report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 3
    pngs, engine = _pdf_to_pngs(pdf, outdir, args.dpi)
    blanks = []
    for p in pngs:
        ratio = _ink_ratio(p)
        if ratio is not None and ratio < 0.002:
            blanks.append(os.path.basename(p))
    sheet = os.path.join(outdir, "contact_sheet.png")
    sheet_info = make_sheet(outdir, sheet, cols=4, tile_w=360) if pngs else {"status": "no_images"}
    report.update({"status": "ok", "pdf": pdf, "pngs": pngs, "blank_pages": blanks,
                   "fonts": _fonts(pdf), "png_engine": engine,
                   "contact_sheet": sheet_info, "elapsed_s": round(time.time() - t0, 1)})
    if args.report:
        write_json(args.report, report)
    print(json.dumps({k: report[k] for k in ("status", "pdf", "render_gap", "elapsed_s")} |
                     {"png_count": len(pngs), "blank_pages": blanks,
                      "fonts": [f["name"] for f in report["fonts"]],
                      "contact_sheet": sheet_info.get("sheet")},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
