# -*- coding: utf-8 -*-
"""Build overview sheets (contact sheets) from the exported slide PNGs, so a whole deck
can be checked with one or two image views instead of one per slide.

    python contact_sheet.py --png-dir OUT/png --out OUT/contact [--per-sheet 6] [--width 760]

Writes <out>/contact-01.png, contact-02.png, ... (slide number drawn under each slide).
Uses Pillow, or PyMuPDF when Pillow is missing; if neither is available it says so and
leaves the per-slide PNGs untouched (exit code 0: this step is a convenience only).
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

GAP, LABEL = 14, 26


def grid(len_group):
    cols = 2 if len_group > 2 else max(1, len_group)
    rows = (len_group + cols - 1) // cols
    return cols, rows


def with_pil(paths, out, per_sheet, width):
    from PIL import Image, ImageDraw
    sheets = []
    for s in range(0, len(paths), per_sheet):
        group = paths[s:s + per_sheet]
        cols, rows = grid(len(group))
        thumbs = []
        for p in group:
            im = Image.open(str(p)).convert("RGB")
            ratio = im.height * width / float(im.width)
            small = im.resize((width, max(1, int(ratio))))
            thumbs.append(small)
        th = max(t.height for t in thumbs)
        sheet_w = cols * width + (cols + 1) * GAP
        sheet_h = rows * (th + LABEL) + (rows + 1) * GAP
        sheet = Image.new("RGB", (sheet_w, sheet_h), "white")
        draw = ImageDraw.Draw(sheet)
        for k, thumb in enumerate(thumbs):
            x = GAP + (k % cols) * (width + GAP)
            y = GAP + (k // cols) * (th + LABEL + GAP)
            sheet.paste(thumb, (x, y))
            draw.rectangle([x, y, x + thumb.width - 1, y + thumb.height - 1], outline=(170, 170, 170))
            draw.text((x + 2, y + th + 4), "slide %d" % (s + k + 1), fill=(60, 60, 60))
        target = out / ("contact-%02d.png" % (len(sheets) + 1))
        sheet.save(str(target))
        sheets.append(str(target))
    return sheets


def with_fitz(paths, out, per_sheet, width):
    fitz = C._fitz()
    if not fitz:
        return []
    sheets = []
    for s in range(0, len(paths), per_sheet):
        group = paths[s:s + per_sheet]
        cols, rows = grid(len(group))
        row_h = int(width * 0.62)
        doc = fitz.open()
        page_w = cols * width + (cols + 1) * GAP
        page_h = rows * (row_h + LABEL) + (rows + 1) * GAP
        page = doc.new_page(width=page_w, height=page_h)
        page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
        for k, p in enumerate(group):
            with fitz.open(str(p)) as im:
                r = im[0].rect
            h = int(width * r.height / float(r.width))
            x = GAP + (k % cols) * (width + GAP)
            y = GAP + (k // cols) * (row_h + LABEL + GAP)
            page.insert_image(fitz.Rect(x, y, x + width, y + h), filename=str(p))
            page.insert_text((x + 2, y + h + 12), "slide %d" % (s + k + 1), fontsize=11)
        target = out / ("contact-%02d.png" % (len(sheets) + 1))
        page.get_pixmap(dpi=72).save(str(target))
        doc.close()
        sheets.append(str(target))
    return sheets


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--png-dir", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--per-sheet", type=int, default=6, help="slides per sheet (max 8)")
    ap.add_argument("--width", type=int, default=760, help="pixel width of one slide on the sheet")
    a = ap.parse_args()
    src, out = Path(a.png_dir), Path(a.out)
    named = sorted(src.glob("slide-*.png"))
    paths = named or sorted(p for p in src.glob("*.png") if not p.name.startswith("contact-"))
    if not paths:
        print("CONTACT no slide PNGs under %s" % src)
        return
    out.mkdir(parents=True, exist_ok=True)
    for old in out.glob("contact-*.png"):
        old.unlink()
    per_sheet = max(1, min(a.per_sheet, 8))
    try:
        sheets = with_pil(paths, out, per_sheet, a.width)
    except ImportError:
        sheets = with_fitz(paths, out, per_sheet, a.width)
    if not sheets:
        print("CONTACT skipped: needs Pillow or PyMuPDF (per-slide PNGs are still available)")
        return
    print("CONTACT %d slide(s) -> %d overview sheet(s): %s" % (len(paths), len(sheets), ", ".join(sheets)))


if __name__ == "__main__":
    main()
