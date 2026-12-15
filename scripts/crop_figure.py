# -*- coding: utf-8 -*-
"""Crop one figure out of a PDF page by position, for when the automatic detection in
extract_assets.py misses a chart (multi-panel, full-width, scan-like pages).

    python crop_figure.py --pdf paper.pdf --page 5 --out work/figures/fig_p005_manual.png
    python crop_figure.py --pdf paper.pdf --page 5 --box 0.08,0.12,0.92,0.46 --out .../fig.png \
        --label "Fig. 3" --caption "Caption text" --index work/figures_index.json

--box is left, top, right, bottom as fractions (0-1) of the page. Without --box the whole
page is rendered, so it can be viewed first to read off the box. Rendering uses PyMuPDF,
else pypdfium2, else pdftoppm + Pillow. With --index the crop is appended to the figure
index (method "manual crop") so the deck can cite it like any other figure.
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402


def render(pdf, page_no, box, target, dpi):
    fitz = C._fitz()
    if fitz:
        with fitz.open(str(pdf)) as doc:
            page = doc[page_no - 1]
            clip = None
            if box:
                r = page.rect
                clip = fitz.Rect(r.x0 + box[0] * r.width, r.y0 + box[1] * r.height,
                                 r.x0 + box[2] * r.width, r.y0 + box[3] * r.height) & r
            page.get_pixmap(dpi=dpi, clip=clip).save(str(target))
        return "pymupdf"
    try:
        import pypdfium2 as pdfium
        from PIL import Image
    except ImportError:
        pdfium = None
    if pdfium is not None:
        with pdfium.PdfDocument(str(pdf)) as doc:
            im = doc[page_no - 1].render(scale=dpi / 72.0).to_pil()
        if box:
            w, h = im.size
            im = im.crop((int(box[0] * w), int(box[1] * h), int(box[2] * w), int(box[3] * h)))
        im.save(str(target))
        return "pypdfium2"
    import shutil
    import subprocess
    import tempfile
    if shutil.which("pdftoppm"):
        try:
            from PIL import Image
        except ImportError:
            return None
        with tempfile.TemporaryDirectory() as tmp:
            prefix = Path(tmp) / "pg"
            subprocess.run(["pdftoppm", "-r", str(dpi), "-png", "-f", str(page_no), "-l", str(page_no),
                            str(pdf), str(prefix)], check=True, capture_output=True, timeout=180)
            src = next(Path(tmp).glob("pg*.png"))
            im = Image.open(str(src))
            if box:
                w, h = im.size
                im = im.crop((int(box[0] * w), int(box[1] * h), int(box[2] * w), int(box[3] * h)))
            im.save(str(target))
        return "pdftoppm"
    return None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--page", type=int, required=True, help="1-based page number")
    ap.add_argument("--box", help="left,top,right,bottom as fractions of the page, e.g. 0.1,0.2,0.9,0.5")
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--label", help="figure number as printed, e.g. 'Fig. 3'")
    ap.add_argument("--caption", help="caption as printed in the paper")
    ap.add_argument("--index", help="figures_index.json to append this crop to")
    a = ap.parse_args()
    box = None
    if a.box:
        try:
            box = [float(x) for x in a.box.split(",")]
        except ValueError:
            box = []
        if len(box) != 4 or not all(0 <= x <= 1 for x in box) or box[0] >= box[2] or box[1] >= box[3]:
            print("CROP failed: --box needs four fractions left,top,right,bottom (0-1)")
            sys.exit(2)
    target = Path(a.out)
    target.parent.mkdir(parents=True, exist_ok=True)
    engine = render(a.pdf, a.page, box, target, a.dpi)
    if not engine or not target.is_file():
        print("CROP failed: needs PyMuPDF, pypdfium2, or pdftoppm + Pillow")
        sys.exit(3)
    note = "CROP page %d box %s -> %s (%s)" % (a.page, a.box or "full page", target, engine)
    if a.index:
        index = C.load_json(a.index, [])
        index = index if isinstance(index, list) else []
        index = [e for e in index if e.get("path") != str(target)]
        index.append({"page": a.page, "bbox_pt": None, "path": str(target), "label": a.label or "",
                      "caption": a.caption or "", "caption_side": "", "method": "manual crop (%s)" % engine})
        C.save_json(index, a.index)
        note += " appended to %s" % a.index
    print(note)


if __name__ == "__main__":
    main()
