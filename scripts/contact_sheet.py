#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""contact_sheet.py - tile page PNGs into one labelled sheet for quick visual review.

Usage:
    python contact_sheet.py --dir previews --out contact_sheet.png [--cols 4] [--width 360]

Every tile keeps its aspect ratio and is labelled with its file stem, so a
reviewer can see the whole deck at a glance and spot broken pages fast.
"""
from __future__ import annotations

import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout  # noqa: E402


def _natural_key(name):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def make_sheet(directory, out, cols=4, tile_w=360):
    from PIL import Image, ImageDraw
    if not os.path.isdir(directory):
        return {"status": "no_directory", "directory": directory, "count": 0}
    files = [f for f in sorted(os.listdir(directory), key=_natural_key)
             if f.lower().endswith((".png", ".jpg", ".jpeg"))]
    if not files:
        return {"status": "no_images", "count": 0}
    thumbs = []
    for f in files:
        with Image.open(os.path.join(directory, f)) as im:
            im = im.convert("RGB")
            ratio = tile_w / im.width
            thumbs.append((f, im.resize((tile_w, max(1, int(im.height * ratio))))))
    tile_h = max(t[1].height for t in thumbs) + 22
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (tile_w + 8) + 8, rows * (tile_h + 8) + 8), "white")
    draw = ImageDraw.Draw(sheet)
    for i, (name, im) in enumerate(thumbs):
        x = 8 + (i % cols) * (tile_w + 8)
        y = 8 + (i // cols) * (tile_h + 8)
        sheet.paste(im, (x, y + 20))
        draw.text((x, y + 4), os.path.splitext(name)[0], fill="black")
        draw.rectangle([x - 1, y + 19, x + im.width, y + 20 + im.height], outline="#999999")
    os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
    sheet.save(out)
    return {"status": "ok", "count": len(thumbs), "sheet": os.path.abspath(out),
            "cols": cols, "rows": rows}


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Build a labelled contact sheet")
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--cols", type=int, default=4)
    ap.add_argument("--width", type=int, default=360)
    args = ap.parse_args(argv)
    print(__import__("json").dumps(make_sheet(args.dir, args.out, args.cols, args.width),
                                ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
