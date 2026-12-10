# -*- coding: utf-8 -*-
"""Step 2: turn the source material into evidence you can cite.

    python extract_assets.py --input-dir /input --out work_dir [--pdf paper.pdf] [--dpi 300]

Produces
  work/source_text/page_NNN.txt   one text file per PDF page (page number = locator)
  work/figures/fig_pPPP_K.png     figure/table crops from the PDF (vector or raster)
  work/figures_index.json         label, page, bbox, caption, path for every crop
  work/source_summary.json        what was extracted, with which engine, and what failed

Figure regions are found from embedded images + clustered vector drawings; each region is
linked to the nearest caption line starting with Figure/Fig./Table/图/表. Nothing here
interprets the science: it only makes the source locatable and citable.
"""
import argparse
import re
import shutil
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

CAPTION = re.compile(r"^\s*((?:Figure|Fig\.?|FIG\.?|Table|TABLE|Tab\.|图|表|Algorithm|Alg\.)\s*\.?\s*\d+[A-Za-z]?)\b[:.．、\s]*(.*)$", re.S)


def pdf_text(pdf, out):
    pages = C.pdf_pages_text(pdf)
    d = out / "source_text"
    d.mkdir(parents=True, exist_ok=True)
    for i, t in enumerate(pages):
        (d / ("page_%03d.txt" % (i + 1))).write_text(t, encoding="utf-8")
    return len(pages)


def merge_rects(rects, gap=10):
    """Union overlapping / nearby boxes (axis lines + bars of one chart form one region)."""
    boxes = [list(r) for r in rects]
    merged = True
    while merged:
        merged = False
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                if a[0] - gap <= b[2] and b[0] - gap <= a[2] and a[1] - gap <= b[3] and b[1] - gap <= a[3]:
                    boxes[i] = [min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])]
                    boxes.pop(j)
                    merged = True
                    break
            if merged:
                break
    return boxes


def pdf_figures(pdf, out, dpi):
    fitz = C._fitz()
    d = out / "figures"
    d.mkdir(parents=True, exist_ok=True)
    index, method = [], "pymupdf"
    if not fitz:
        if shutil.which("pdfimages"):
            r = shutil.which("pdfimages")
            import subprocess
            subprocess.run([r, "-png", "-p", str(pdf), str(d / "img")], capture_output=True, timeout=300)
            for p in sorted(d.glob("img-*.png")):
                m = re.match(r"img-(\d+)-(\d+)\.png", p.name)
                index.append({"page": int(m.group(1)) if m else None, "path": str(p),
                              "label": "", "caption": "", "method": "pdfimages (no bbox)"})
            method = "pdfimages"
        return index, method
    with fitz.open(str(pdf)) as doc:
        for pno, page in enumerate(doc):
            rects = []
            for info in page.get_image_info():
                rects.append(info["bbox"])
            draws = [dr["rect"] for dr in page.get_drawings()]
            # drop the page background and text underlines / table rules: thin or page-sized
            draws = [r for r in draws if r.width * r.height < 0.5 * page.rect.width * page.rect.height
                     and (r.height > 3 or r.width < 60)]
            rects += [tuple(r) for r in draws]
            blocks = []
            for b in page.get_text("blocks"):
                m = CAPTION.match(b[4] or "")
                if m:
                    blocks.append((fitz.Rect(b[:4]), m.group(1).strip(), " ".join(b[4].split())[:300]))
            big = page.rect.width * page.rect.height
            cand = []
            for b in merge_rects(rects):
                b = list(b)
                for _ in range(3):   # absorb tick labels / axis titles / legends next to the graphics
                    grown = False
                    for blk in page.get_text("blocks"):
                        r = fitz.Rect(blk[:4])
                        if r.height > 36 or r.width > 0.6 * page.rect.width or CAPTION.match(blk[4] or ""):
                            continue
                        near = (r.x0 - 28 < b[2] and b[0] - 28 < r.x1 and r.y0 - 28 < b[3] and b[1] - 28 < r.y1)
                        inside = b[0] - 2 <= r.x0 and r.x1 <= b[2] + 2 and b[1] - 2 <= r.y0 and r.y1 <= b[3] + 2
                        if near and not inside:
                            b = [min(b[0], r.x0), min(b[1], r.y0), max(b[2], r.x1), max(b[3], r.y1)]
                            grown = True
                    if not grown:
                        break
                w, h = b[2] - b[0], b[3] - b[1]
                if w >= 90 and h >= 55 and w * h < 0.6 * big:
                    cand.append(b)
            for k, b in enumerate(cand):
                clip = fitz.Rect(b) + (-4, -4, 4, 4)
                clip = clip & page.rect
                below = sorted([c for c in blocks if c[0].y0 >= b[3] - 6 and c[0].y0 - b[3] < 90
                                and c[0].x0 < b[2] and c[0].x1 > b[0]], key=lambda c: c[0].y0)
                above = sorted([c for c in blocks if c[0].y1 <= b[1] + 6 and b[1] - c[0].y1 < 60
                                and c[0].x0 < b[2] and c[0].x1 > b[0]], key=lambda c: -c[0].y1)
                hit = (below or above or [None, None, None])[0]
                name = "fig_p%03d_%d.png" % (pno + 1, k + 1)
                page.get_pixmap(dpi=dpi, clip=clip).save(str(d / name))
                index.append({"page": pno + 1, "bbox_pt": [round(v, 1) for v in b], "path": str(d / name),
                              "label": hit[1] if hit else "", "caption": hit[2] if hit else "",
                              "caption_side": ("below" if below else "above") if hit else "",
                              "method": "pymupdf region"})
    return index, method


def office_text(path, out):
    """Text + images from a source .pptx/.docx (research material that is not a PDF)."""
    d = out / "source_text"
    d.mkdir(parents=True, exist_ok=True)
    res = {"file": str(path), "units": 0, "images": []}
    with zipfile.ZipFile(str(path)) as z:
        names = z.namelist()
        if path.suffix.lower() == ".pptx":
            slides = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                            key=lambda s: int(re.findall(r"\d+", s)[-1]))
            for i, n in enumerate(slides):
                xml = z.read(n).decode("utf-8", "replace")
                paras = ["".join(re.findall(r"<a:t>([^<]*)</a:t>", p)) for p in re.findall(r"<a:p>.*?</a:p>", xml, flags=re.S)]
                (d / ("slide_%03d.txt" % (i + 1))).write_text("\n".join(x for x in paras if x), encoding="utf-8")
            res["units"] = len(slides)
        else:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
            paras = ["".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", p)) for p in re.findall(r"<w:p[ >].*?</w:p>", xml, flags=re.S)]
            (d / "document.txt").write_text("\n".join(paras), encoding="utf-8")
            res["units"] = len(paras)
        imgdir = out / "figures"
        imgdir.mkdir(exist_ok=True)
        for n in names:
            if "/media/" in n and not n.endswith("/"):
                target = imgdir / Path(n).name
                target.write_bytes(z.read(n))
                res["images"].append(str(target))
    return res


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input-dir", default="/input")
    ap.add_argument("--out", default="work")
    ap.add_argument("--pdf")
    ap.add_argument("--dpi", type=int, default=300)
    a = ap.parse_args()
    base, out = Path(a.input_dir), Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    summary = {"pdf": None, "pdf_pages": 0, "text_engine": None, "figure_method": None,
               "figures": 0, "other_sources": [], "problems": []}
    pdf = Path(a.pdf) if a.pdf else None
    if pdf is None and base.is_dir():
        cands = sorted([p for p in base.rglob("*.pdf") if not p.name.startswith("~$")],
                       key=lambda p: -p.stat().st_size)
        pdf = cands[0] if cands else None
        extra = [str(p) for p in cands[1:]]
        if extra:
            summary["problems"].append("more than one PDF; used the largest, ignored: %s" % extra)
    index = []
    if pdf and pdf.is_file():
        summary["pdf"] = str(pdf)
        try:
            summary["pdf_pages"] = pdf_text(pdf, out)
            summary["text_engine"] = "pymupdf" if C._fitz() else ("pdftotext" if shutil.which("pdftotext") else None)
            index, method = pdf_figures(pdf, out, a.dpi)
            summary["figure_method"] = method
            summary["figures"] = len(index)
            if not summary["text_engine"]:
                summary["problems"].append("no PDF text engine (PyMuPDF/pdftotext): page text unavailable; "
                                           "use the OCR tool on rendered pages and record it")
        except Exception as e:
            summary["problems"].append("PDF extraction failed: %s: %s" % (type(e).__name__, e))
    elif base.is_dir():
        for p in sorted(base.rglob("*")):
            if p.suffix.lower() in (".pptx", ".docx") and not p.name.startswith("~$"):
                try:
                    summary["other_sources"].append(office_text(p, out))
                except Exception as e:
                    summary["problems"].append("source %s unreadable: %s" % (p.name, e))
            elif p.suffix.lower() in (".md", ".txt") and p.name != "task.md":
                (out / "source_text").mkdir(parents=True, exist_ok=True)
                shutil.copy(p, out / "source_text" / p.name)
                summary["other_sources"].append({"file": str(p), "units": None, "images": []})
        if not summary["other_sources"]:
            summary["problems"].append("no PDF/DOCX/PPTX/MD source found under %s" % base)
    C.save_json(index, out / "figures_index.json")
    C.save_json(summary, out / "source_summary.json")
    print("SOURCE pdf=%s pages=%s text=%s figures=%d (%s)" % (
        summary["pdf"], summary["pdf_pages"], summary["text_engine"], summary["figures"], summary["figure_method"]))
    for o in summary["other_sources"]:
        print("SOURCE office/text file: %s (units=%s, images=%d)" % (o["file"], o["units"], len(o["images"])))
    for f in index:
        print("  p.%-3s %-10s %-28s %s" % (f.get("page"), f.get("label") or "-", Path(f["path"]).name,
                                            (f.get("caption") or "")[:70]))
    for p in summary["problems"]:
        print("  PROBLEM:", p)
    print("saved %s, %s" % (out / "figures_index.json", out / "source_text"))


if __name__ == "__main__":
    main()
