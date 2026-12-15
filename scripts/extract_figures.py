#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""extract_figures.py - crop figures out of a source PDF with provenance.

Usage:
    python extract_figures.py --pdf paper.pdf --outdir figures \
        [--index figures_index.json] [--dpi 200]

Strategy (PyMuPDF first):
  1. locate caption lines ("Figure 3", "Fig. 3", "图 3", "Table 2") with bboxes;
  2. for each caption, union the image blocks (and drawing blocks) that sit
     above it in the same column and below the previous caption;
  3. render that clip at the requested dpi -> PNG, and record page, bbox,
     caption, confidence and sha256.
Fallback (no PyMuPDF): pdftotext -bbox-layout for captions + pdftoppm crops
between consecutive captions (lower confidence, recorded honestly).

The agent must visually inspect the crops; a crop is a candidate, not a proof.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, sha256_file, write_json  # noqa: E402

CAPTION_RE = re.compile(r"^\s*(Figure|Fig\.?|图|Table|表)\s*\.?\s*([0-9]{1,3}[a-zA-Z]?)\b",
                        re.IGNORECASE)
MIN_W = 40.0
MIN_H = 40.0


def _fitz_blocks(page):
    data = page.get_text("dict")
    images, drawings, captions = [], [], []
    for b in data.get("blocks", []):
        if b.get("type") == 1:
            bbox = b.get("bbox")
            if bbox:
                images.append(bbox)
        elif b.get("type") == 0:
            lines = b.get("lines", [])
            # a caption is normally a short standalone block, not a body paragraph
            if len(lines) > 3:
                continue
            for line in lines:
                text = "".join(s.get("text", "") for s in line.get("spans", []))
                m = CAPTION_RE.match(text)
                if m and line.get("bbox"):
                    captions.append({"bbox": line["bbox"], "text": text.strip(),
                                     "number": m.group(2)})
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if r is not None:
                drawings.append((r.x0, r.y0, r.x1, r.y1))
    except Exception:  # noqa: BLE001
        pass
    return images, drawings, captions


def _union(boxes):
    if not boxes:
        return None
    return (min(b[0] for b in boxes), min(b[1] for b in boxes),
            max(b[2] for b in boxes), max(b[3] for b in boxes))


def _crop_with_fitz(pdf, outdir, dpi):
    import fitz
    doc = fitz.open(pdf)
    os.makedirs(outdir, exist_ok=True)
    items = []
    for pno, page in enumerate(doc, 1):
        images, drawings, captions = _fitz_blocks(page)
        if not captions:
            continue
        captions.sort(key=lambda c: (c["bbox"][1], c["bbox"][0]))
        prev_bottom = 36.0
        for n, cap in enumerate(captions, 1):
            cb = cap["bbox"]
            col_x0, col_x1 = cb[0] - 24, cb[2] + 24
            boxes = [b for b in images
                     if b[3] <= cb[1] + 2 and b[1] >= prev_bottom - 2
                     and b[2] >= col_x0 - 10 and b[0] <= col_x1 + 10]
            conf = "high"
            if not boxes:
                boxes = [b for b in drawings
                         if b[3] <= cb[1] + 2 and b[1] >= prev_bottom - 2
                         and b[2] >= col_x0 - 10 and b[0] <= col_x1 + 10
                         and (b[2] - b[0]) >= MIN_W and (b[3] - b[1]) >= MIN_H]
                conf = "medium" if boxes else "low"
            rect = _union(boxes) if boxes else None
            if rect is None:
                rect = (col_x0, max(prev_bottom, cb[1] - 240), col_x1, cb[1] - 2)
            if conf == "medium":
                # vector plots: include the title above and axis labels below
                rect = (max(0, rect[0] - 30), max(prev_bottom, rect[1] - 40),
                        rect[2] + 12, min(cb[1] - 2, rect[3] + 28))
            pad = 3.0
            rect = (max(0, rect[0] - pad), max(0, rect[1] - pad),
                    min(page.rect.width, rect[2] + pad),
                    min(page.rect.height, rect[3] + pad))
            if rect[2] - rect[0] < MIN_W or rect[3] - rect[1] < MIN_H:
                prev_bottom = cb[3]
                continue
            name = "fig_p%02d_%02d.png" % (pno, n)
            out = os.path.join(outdir, name)
            try:
                pix = page.get_pixmap(clip=fitz.Rect(*rect), dpi=dpi)
                pix.save(out)
            except Exception:  # noqa: BLE001
                prev_bottom = cb[3]
                continue
            items.append({
                "path": os.path.abspath(out), "page": pno,
                "caption": cap["text"][:300], "number": cap["number"],
                "bbox_pt": [round(v, 1) for v in rect],
                "width_px": pix.width, "height_px": pix.height,
                "confidence": conf, "sha256": sha256_file(out),
                "method": "pymupdf-clip",
            })
            prev_bottom = cb[3]
    doc.close()
    return items


def _crop_with_poppler(pdf, outdir, dpi):
    """Coarse fallback: crop the band between consecutive captions."""
    os.makedirs(outdir, exist_ok=True)
    out = subprocess.run(["pdftotext", "-bbox-layout", pdf, "-"], capture_output=True)
    if out.returncode != 0:
        return []
    xml = out.stdout.decode("utf-8", "replace")
    pages = re.findall(r"<page width=\"([\d.]+)\" height=\"([\d.]+)\">(.*?)</page>", xml, re.S)
    items = []
    for pno, (pw, ph, body) in enumerate(pages, 1):
        caps = []
        for m in re.finditer(r"<line xMin=\"([\d.]+)\" yMin=\"([\d.]+)\" xMax=\"([\d.]+)\" "
                             r"yMax=\"([\d.]+)\">(.*?)</line>", body, re.S):
            text = re.sub(r"<[^>]+>", "", m.group(5))
            text = " ".join(text.split())
            cm = CAPTION_RE.search(text)
            if cm:
                caps.append((float(m.group(1)), float(m.group(2)),
                             float(m.group(3)), float(m.group(4)), text, cm.group(2)))
        caps.sort(key=lambda c: c[1])
        prev = 36.0
        for n, cap in enumerate(caps, 1):
            x0, y0, x1, y1, text, num = cap
            top = max(prev, 0)
            if y0 - top < MIN_H:
                prev = y1
                continue
            name = "fig_p%02d_%02d.png" % (pno, n)
            path = os.path.join(outdir, name)
            scale = dpi / 72.0
            cmd = ["pdftoppm", "-f", str(pno), "-l", str(pno), "-r", str(dpi),
                   "-x", str(int(x0 * scale)), "-y", str(int(top * scale)),
                   "-W", str(max(1, int((x1 - x0) * scale))),
                   "-H", str(max(1, int((y0 - top) * scale))),
                   "-png", "-singlefile", pdf, os.path.splitext(path)[0]]
            r = subprocess.run(cmd, capture_output=True)
            if r.returncode != 0 or not os.path.isfile(path):
                prev = y1
                continue
            items.append({"path": os.path.abspath(path), "page": pno,
                          "caption": text[:300], "number": num,
                          "bbox_pt": [round(x0, 1), round(top, 1), round(x1, 1), round(y0, 1)],
                          "confidence": "low", "sha256": sha256_file(path),
                          "method": "pdftoppm-band"})
            prev = y1
    return items


def _extract_embedded(pdf, outdir):
    import fitz
    doc = fitz.open(pdf)
    os.makedirs(outdir, exist_ok=True)
    items = []
    for pno, page in enumerate(doc, 1):
        for i, img in enumerate(page.get_images(full=True), 1):
            xref = img[0]
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.n - pix.alpha >= 4:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                name = "img_p%02d_%02d.png" % (pno, i)
                out = os.path.join(outdir, name)
                pix.save(out)
                items.append({"path": os.path.abspath(out), "page": pno,
                              "caption": "(embedded image, caption unknown)",
                              "number": None, "confidence": "low",
                              "sha256": sha256_file(out), "method": "embedded-image"})
            except Exception:  # noqa: BLE001
                continue
    doc.close()
    return items


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Extract candidate figures from a PDF")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--outdir", required=True)
    ap.add_argument("--index", default=None)
    ap.add_argument("--dpi", type=int, default=200)
    args = ap.parse_args(argv)
    if not os.path.isfile(args.pdf):
        print(json.dumps({"status": "error", "reason": "PDF_NOT_FOUND:%s" % args.pdf},
                         ensure_ascii=False))
        return 2
    method = "pymupdf"
    items = []
    try:
        items = _crop_with_fitz(args.pdf, args.outdir, args.dpi)
    except Exception as exc:  # noqa: BLE001
        method = "pdftoppm"
        try:
            items = _crop_with_poppler(args.pdf, args.outdir, args.dpi)
        except Exception as exc2:  # noqa: BLE001
            print(json.dumps({"status": "failed", "reason": "EXTRACT_FAILED:%s;%s" % (
                type(exc).__name__, type(exc2).__name__)}, ensure_ascii=False))
            return 2
    if not items:
        try:
            items = _extract_embedded(args.pdf, args.outdir)
            method = "embedded"
        except Exception:  # noqa: BLE001
            pass
    index = {"pdf": os.path.abspath(args.pdf), "sha256": sha256_file(args.pdf),
             "method": method, "dpi": args.dpi, "figures": items}
    if args.index:
        write_json(args.index, index)
    print(json.dumps({"status": "ok" if items else "no_figures", "method": method,
                      "count": len(items), "out": args.outdir,
                      "low_confidence": sum(1 for i in items if i["confidence"] == "low")},
                     ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
