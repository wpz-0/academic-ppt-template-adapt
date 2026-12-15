#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_evidence.py - machine-check that slide text is backed by the source.

Usage:
    python verify_evidence.py --outline outline.json \
        --fulltext materials_fulltext.txt --out evidence_report.json \
        [--figures-index figures_index.json]

Checks per page:
  * every evidence quote is found verbatim (whitespace/quote-mark normalized)
    in the merged source fulltext; otherwise a shingle-overlap score is given;
  * every number on the slide appears in the page's evidence quote or in the
    source page named by the locator (prevents invented numbers);
  * every "Figure N" / "图 N" reference on the slide exists in the extracted
    figure index (prevents dangling figure references).

This is a check, not a generator: a failed page must be fixed in the outline.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from difflib import SequenceMatcher

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, normalize_text_for_match, write_json  # noqa: E402

NUM_RE = re.compile(r"(?<![\w.])[+-]?\d+(?:\.\d+)?%?")
FIG_RE = re.compile(r"(?:图|Figure|Fig\.?)\s*(\d{1,3})", re.IGNORECASE)
LOC_PAGE_RE = re.compile(r"p\.?\s*(\d{1,3})", re.IGNORECASE)


def _shingles(text, n=8):
    t = normalize_text_for_match(text)
    return {t[i:i + n] for i in range(max(0, len(t) - n + 1))}


def _quote_status(quote, fulltext_norm):
    q = normalize_text_for_match(quote)
    if not q:
        return {"found": True, "similarity": 1.0, "note": "empty quote"}
    if q in fulltext_norm:
        return {"found": True, "similarity": 1.0}
    sh = _shingles(q)
    if not sh:
        return {"found": False, "similarity": 0.0}
    # shingle containment ratio: cheap and robust to line breaks / hyphenation
    hits = sum(1 for s in sh if s in fulltext_norm)
    ratio = hits / len(sh)
    if ratio >= 0.85:
        return {"found": True, "similarity": round(ratio, 3), "note": "near-verbatim"}
    best = 0.0
    step = max(1, len(q) // 8)
    for start in range(0, max(1, len(fulltext_norm) - len(q)), step):
        r = SequenceMatcher(None, q, fulltext_norm[start:start + len(q)]).quick_ratio()
        if r > 0.9:
            best = max(best, SequenceMatcher(None, q, fulltext_norm[start:start + len(q)]).ratio())
    return {"found": False, "similarity": round(max(best, ratio), 3),
            "note": "paraphrase or absent - quote the source verbatim"}


def _page_text(fulltext, locator):
    if not locator:
        return ""
    m = LOC_PAGE_RE.search(locator)
    if not m:
        return ""
    page = m.group(1)
    marker = "p.%s ===" % page
    i = fulltext.find(marker)
    if i < 0:
        return ""
    j = fulltext.find("=== [", i + len(marker))
    return fulltext[i:j if j > 0 else len(fulltext)]


def verify(outline, fulltext, figures_index=None):
    norm = normalize_text_for_match(fulltext)
    known_figs = set()
    if figures_index:
        for f in figures_index.get("figures", []):
            if f.get("number"):
                known_figs.add(str(f["number"]))
    pages_out = []
    for page in outline.get("pages", []):
        pno = page.get("page_no")
        quotes = []
        ev = page.get("evidence") or []
        ev = ev if isinstance(ev, list) else [ev]
        for e in ev:
            q = e.get("quote") or ""
            st = _quote_status(q, norm) if q else {"found": False, "similarity": 0,
                                                   "note": "no quote"}
            quotes.append({"locator": e.get("locator"), "quote": q[:160],
                           "strength": e.get("strength"), **st})
        text_parts = [page.get("title", "")]
        for b in page.get("bullets") or []:
            text_parts.append(b.get("text", "") if isinstance(b, dict) else str(b))
        for f in page.get("figures") or []:
            text_parts.append(f.get("caption", "") or "")
        text = "\n".join(text_parts)
        quote_blob = normalize_text_for_match(" ".join(q.get("quote", "") for q in quotes))
        numbers = []
        for raw in NUM_RE.findall(text):
            token = raw.rstrip(".,;:")
            if len(token.replace(".", "").replace("%", "")) < 2 and not token.isdigit():
                continue
            in_quote = normalize_text_for_match(token) in quote_blob
            in_page = False
            for e in ev:
                page_text = _page_text(fulltext, e.get("locator", ""))
                if page_text and normalize_text_for_match(token) in normalize_text_for_match(page_text):
                    in_page = True
                    break
            numbers.append({"token": raw, "backed": bool(in_quote or in_page),
                            "in_quote": in_quote, "in_source_page": in_page})
        figs = []
        for m in FIG_RE.finditer(text):
            n = m.group(1)
            ok = (not known_figs) or (n in known_figs)
            figs.append({"ref": m.group(0), "number": n, "known": ok})
        status = "ok"
        if any(not q["found"] for q in quotes):
            status = "quote_mismatch"
        elif any(not n["backed"] for n in numbers):
            status = "unbacked_number"
        elif any(not f["known"] for f in figs):
            status = "unknown_figure_ref"
        pages_out.append({"page": pno, "status": status, "quotes": quotes,
                          "numbers": numbers, "figure_refs": figs})
    bad = [p for p in pages_out if p["status"] != "ok"]
    return {"pages": pages_out,
            "summary": {"pages": len(pages_out), "ok": len(pages_out) - len(bad),
                        "failed": len(bad), "failed_pages": [p["page"] for p in bad]},
            "status": "ok" if not bad else "failed"}


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Verify slide evidence against the source")
    ap.add_argument("--outline", required=True)
    ap.add_argument("--fulltext", required=True)
    ap.add_argument("--out", default=None)
    ap.add_argument("--figures-index", default=None)
    args = ap.parse_args(argv)
    with open(args.outline, "r", encoding="utf-8") as fh:
        outline = json.load(fh)
    with open(args.fulltext, "r", encoding="utf-8", errors="replace") as fh:
        fulltext = fh.read()
    fig_index = None
    if args.figures_index and os.path.isfile(args.figures_index):
        with open(args.figures_index, "r", encoding="utf-8") as fh:
            fig_index = json.load(fh)
    report = verify(outline, fulltext, fig_index)
    if args.out:
        write_json(args.out, report)
    print(json.dumps({"status": report["status"], "summary": report["summary"],
                      "out": args.out}, ensure_ascii=False, indent=2))
    return 0 if report["status"] == "ok" else 1


if __name__ == "__main__":
    sys.exit(main())
