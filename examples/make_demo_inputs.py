# -*- coding: utf-8 -*-
"""Create DEMO inputs for academic-ppt-adapt (a template with a real master/layouts, two
starting slides, two figures and a content plan). Everything here is an EXAMPLE, not a
benchmark case.

    python make_demo_inputs.py --out demo_inputs
    python ../scripts/build_deck.py --template demo_inputs/template.pptx \
        --plan demo_inputs/content_plan.json --out demo_output
"""
import argparse
import json
import re
import shutil
import zipfile
from pathlib import Path

APPT = None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="demo_inputs")
    a = ap.parse_args()
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    try:
        from pptx import Presentation
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Inches, Pt
    except ImportError:
        raise SystemExit("python-pptx is required: python -m pip install python-pptx")

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    master = prs.slide_masters[0]
    for ph in master.placeholders:
        if ph.placeholder_format.idx == 0:            # title band used by every layout
            ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(0.35), Inches(11.9), Inches(0.9)
    helper = prs.slides.add_slide(prs.slide_layouts[6])  # scratch slide: masters cannot add shapes
    bar = helper.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.16))
    bar.fill.solid()
    bar.fill.fore_color.rgb = RGBColor(0x1F, 0x6F, 0x78)
    bar.line.fill.background()
    master.shapes._spTree.append(bar._element)          # move it onto the master
    lst = prs.slides._sldIdLst                           # drop the scratch slide
    prs.part.drop_rel(lst[0].rId)
    lst.remove(lst[0])
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            if ph.placeholder_format.idx == 0:
                ph.left, ph.top, ph.width, ph.height = Inches(0.7), Inches(0.45), Inches(11.9), Inches(0.8)
            elif ph.placeholder_format.idx in (1, 10, 11):
                ph.left, ph.top, ph.width = Inches(0.7), Inches(1.45), Inches(11.9)
                ph.height = Inches(5.3)
    # starting slide 0: the sample cover the plan clones
    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text = "Demo Lab Report Title"
    s0.placeholders[1].text = "Presenter   2026"
    # starting slide 1: a styled results slide (accent rule under the title)
    s1 = prs.slides.add_slide(prs.slide_layouts[1])
    s1.shapes.title.text = "Sample result slide"
    s1.placeholders[1].text = "Replace me"
    rule = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.7), Inches(1.3), Inches(2.2), Pt(4))
    rule.fill.solid()
    rule.fill.fore_color.rgb = RGBColor(0xE8, 0xA3, 0x3D)
    rule.line.fill.background()
    raw = out / "_raw.pptx"
    prs.save(str(raw))
    # theme: accent + East-Asian theme font
    with zipfile.ZipFile(str(raw)) as zin, zipfile.ZipFile(str(out / "template.pptx"), "w",
                                                           zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("ppt/theme/theme"):
                txt = data.decode("utf-8")
                txt = txt.replace('<a:srgbClr val="4472C4"/>', '<a:srgbClr val="1F6F78"/>')
                txt = txt.replace('<a:ea typeface=""/>', '<a:ea typeface="Microsoft YaHei"/>')
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    raw.unlink()
    # figures: one raster chart + one vector chart
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import numpy as np
        x = np.arange(1, 9)
        fig, ax = plt.subplots(figsize=(6, 4), dpi=200)
        ax.plot(x, 12 + 9 * (1 - np.exp(-0.5 * x)), marker="o", label="Proposed")
        ax.plot(x, 12 + 5 * (1 - np.exp(-0.4 * x)), marker="s", label="Baseline")
        ax.set_xlabel("Epoch"), ax.set_ylabel("Accuracy (%)"), ax.legend()
        fig.tight_layout()
        fig.savefig(str(out / "fig1.png")), plt.close(fig)
        fig, ax = plt.subplots(figsize=(6, 3.6), dpi=200)
        ax.bar(["A", "B", "C", "D"], [71.2, 74.5, 76.8, 79.3], color="#1F6F78")
        ax.set_ylabel("Score")
        fig.tight_layout()
        fig.savefig(str(out / "fig2.svg")), plt.close(fig)
    except Exception as e:  # the demo still works without matplotlib
        print("figures skipped:", e)
    plan = {
        "case_id": "demo-example",
        "deck": {"short_title": "Demo Lab \u2013 Example only"},
        "page_numbers": True,
        "slides": [
            {"id": "s01", "role": "cover", "clone_from": 0,
             "title": "Self-Checking Layouts for Academic Slides",
             "subtitle": "A demo deck produced by academic-ppt-adapt (EXAMPLE OUTPUT, not a benchmark case)",
             "presenter": "Demo Author", "affiliation": "Demo University", "date": "2026-12",
             "notes": "Opening: state the problem in one sentence."},
            {"id": "s02", "role": "agenda", "title": "Outline of the talk",
             "bullets": ["Research question", "Method", "Results", "Limitations and conclusion"],
             "evidence": [{"claim": "structure of the talk", "source": "Section 1-6"}],
             "notes": "Keep the outline to twenty seconds."},
            {"id": "s03", "role": "content", "title": "Problem: text overflows after a template change",
             "bullets": ["Titles written for a wide layout wrap to three lines",
                         "Body placeholders shrink to an unreadable size",
                         "Figure numbers and captions no longer match"],
             "takeaway": "Fitting must be explicit, recorded and reproducible.",
             "evidence": [{"claim": "overflow is the common failure", "source": "demo text"}],
             "notes": "Explain why shrinking the font is not a fix."},
            {"id": "s04", "role": "figure", "clone_from": 1,
             "title": "Accuracy improves with self-checking layouts",
             "figure": {"path": str(out / "fig1.png"), "fig_id": "Fig. 1",
                        "caption": "Demo curves; values are illustrative only.",
                        "source": "demo_inputs/fig1.png", "fit": "contain"},
             "bullets": ["Gap grows after epoch 3", "Differences are illustrative"],
             "takeaway": "Figure and text share the page without distortion.",
             "evidence": [{"claim": "illustrative curve", "source": "demo_inputs/fig1.png"}],
             "notes": "Point at the curve while stating the claim."},
            {"id": "s05", "role": "two", "title": "Baseline versus template-aware fitting",
             "columns": [{"heading": "Baseline agent",
                          "bullets": ["Pastes paper paragraphs", "Font shrinks below 12 pt"]},
                         {"heading": "With the skill",
                          "bullets": ["Page-level claims", "Sizes follow a ladder"]}],
             "evidence": [{"claim": "comparison is illustrative", "source": "demo"}],
             "notes": "Stress that the comparison here is an example."},
            {"id": "s06", "role": "table", "title": "Demo scores by condition",
             "table": {"header": ["Condition", "Pages", "Overflow"],
                       "rows": [["Baseline", "12", "5"], ["With skill", "12", "0"]]},
             "evidence": [{"claim": "numbers are illustrative", "source": "demo"}],
             "notes": "All numbers are examples."},
            {"id": "s07", "role": "figure", "title": "Vector figure is rasterised, never stretched",
             "figure": {"path": str(out / "fig2.svg"), "fig_id": "Fig. 2",
                        "caption": "Demo bars.", "source": "demo_inputs/fig2.svg"},
             "evidence": [{"claim": "illustrative", "source": "demo"}],
             "notes": "Mention the rasterisation record."},
            {"id": "s08", "role": "ending", "title": "Thank you \u2014 questions welcome",
             "evidence": [], "notes": "Stop and wait."},
        ],
    }
    (out / "content_plan.json").write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    print("demo inputs written to", out.resolve())


if __name__ == "__main__":
    main()
