#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""parse_materials.py - index the case's source materials (read-only).

Usage:
    python parse_materials.py --input <file-or-dir> --out materials_index.json \
        [--fulltext /app/work/materials_fulltext.txt]

Handles PDF (PyMuPDF first, pdftotext fallback), DOCX (python-docx when
present), TXT/MD/JSON. Writes per-file sha256, page/section text, figure and
table captions with page numbers, and a merged fulltext used by
verify_evidence.py as the verbatim-quote ground truth.

Exit codes: 0 ok/partial, 2 no readable input.
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, sha256_file, write_json  # noqa: E402

CAPTION_RE = re.compile(
    r"^\s*(?:(figure|fig\.?|图|table|表|tab\.?)\s*\.?\s*([0-9]{1,3}[a-zA-Z]?))\b",
    re.IGNORECASE)
HEADING_RE = re.compile(r"^\s*(?:[IVX]{1,4}\.|\d{1,2}\.?\d{0,2}\s+|[A-Z]\.?\s+)?"
                        r"[A-Z\u4e00-\u9fff][^\n]{2,80}$")
TEXT_EXT = {".txt", ".md", ".markdown", ".json", ".csv", ".tsv", ".rst", ".tex", ".html"}


def _pdf_pages_fitz(path):
    import fitz  # PyMuPDF
    doc = fitz.open(path)
    pages = []
    for i, page in enumerate(doc, 1):
        pages.append({"page": i, "text": page.get_text("text") or "",
                      "width": page.rect.width, "height": page.rect.height})
    doc.close()
    return pages


def _pdf_pages_pdftotext(path):
    out = subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True)
    if out.returncode != 0:
        raise RuntimeError("pdftotext failed")
    raw = out.stdout.decode("utf-8", "replace")
    chunks = raw.split("\f")
    pages = []
    for i, chunk in enumerate(chunks, 1):
        if chunk.strip() or i < len(chunks):
            pages.append({"page": i, "text": chunk})
    return pages


def parse_pdf(path):
    engine = None
    pages = []
    errors = []
    for name, fn in (("pymupdf", _pdf_pages_fitz), ("pdftotext", _pdf_pages_pdftotext)):
        try:
            pages = fn(path)
            engine = name
            break
        except Exception as exc:  # noqa: BLE001
            errors.append("%s:%s" % (name, type(exc).__name__))
    return engine, pages, errors


def parse_docx(path):
    from docx import Document
    doc = Document(path)
    paras = [p.text for p in doc.paragraphs if p.text.strip()]
    tables = []
    for t in doc.tables:
        rows = [" | ".join(c.text.strip() for c in r.cells) for r in t.rows]
        tables.append("\n".join(rows))
    return paras, tables


def _captions(text):
    out = []
    for line in (text or "").splitlines():
        m = CAPTION_RE.match(line)
        if m:
            kind = m.group(1).lower()
            kind = "figure" if kind in ("figure", "fig", "fig.", "图") else "table"
            out.append({"kind": kind, "number": m.group(2),
                        "caption": line.strip()[:300]})
    return out


def index_file(path):
    ext = os.path.splitext(path)[1].lower()
    rec = {"path": os.path.abspath(path), "sha256": sha256_file(path),
           "bytes": os.path.getsize(path), "status": "ok", "engine": None,
           "pages": [], "captions": [], "errors": []}
    try:
        if ext == ".pdf":
            engine, pages, errors = parse_pdf(path)
            rec["engine"] = engine
            rec["errors"].extend(errors)
            total = 0
            for p in pages:
                text = p.get("text") or ""
                total += len(text)
                caps = _captions(text)
                for c in caps:
                    c["page"] = p["page"]
                rec["captions"].extend(caps)
                rec["pages"].append({"page": p["page"], "chars": len(text),
                                     "text": text})
            rec["text_chars"] = total
            if total < 200 * max(1, len(pages)):
                rec["status"] = "low_text"
                rec["errors"].append("LOW_TEXT_LAYER: possible scanned PDF, OCR may be needed")
        elif ext == ".docx":
            paras, tables = parse_docx(path)
            text = "\n".join(paras + tables)
            rec["engine"] = "python-docx"
            rec["pages"].append({"page": 1, "chars": len(text), "text": text})
            rec["captions"] = _captions(text)
            rec["text_chars"] = len(text)
        elif ext in TEXT_EXT:
            with io.open(path, "r", encoding="utf-8", errors="replace") as fh:
                text = fh.read()
            rec["engine"] = "text"
            rec["pages"].append({"page": 1, "chars": len(text), "text": text})
            rec["captions"] = _captions(text)
            rec["text_chars"] = len(text)
        else:
            rec["status"] = "unsupported"
            rec["errors"].append("UNSUPPORTED_TYPE:%s" % ext)
    except Exception as exc:  # noqa: BLE001
        rec["status"] = "error"
        rec["errors"].append("%s:%s" % (type(exc).__name__, exc))
    return rec


def collect_inputs(target):
    if os.path.isfile(target):
        return [target]
    if os.path.isdir(target):
        out = []
        for root, dirs, files in os.walk(target):
            dirs[:] = [d for d in dirs if d not in (".git", "__pycache__", "node_modules")]
            for f in sorted(files):
                if os.path.splitext(f)[1].lower() in ({".pdf", ".docx"} | TEXT_EXT):
                    out.append(os.path.join(root, f))
        return sorted(out)
    return []


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Index source materials (read-only)")
    ap.add_argument("--input", required=True)
    ap.add_argument("--out", default=None)
    ap.add_argument("--fulltext", default=None)
    args = ap.parse_args(argv)

    files = collect_inputs(args.input)
    records = [index_file(p) for p in files]
    fulltext_parts = []
    for rec in records:
        for p in rec["pages"]:
            fulltext_parts.append("=== [%s] p.%s ===\n%s" % (
                os.path.basename(rec["path"]), p["page"], p["text"]))
    fulltext = "\n\n".join(fulltext_parts)

    index = {
        "input": os.path.abspath(args.input),
        "files": [{k: v for k, v in r.items() if k != "pages"} for r in records],
        "page_texts": [{"file": r["path"], "pages": r["pages"]} for r in records],
        "captions": [{"file": r["path"], **c} for r in records for c in r["captions"]],
        "stats": {
            "files": len(records),
            "ok_files": sum(1 for r in records if r["status"] == "ok"),
            "low_text_files": sum(1 for r in records if r["status"] == "low_text"),
            "total_chars": sum(r.get("text_chars", 0) for r in records),
            "captions": sum(len(r["captions"]) for r in records),
        },
    }
    if args.out:
        write_json(args.out, index)
    if args.fulltext:
        os.makedirs(os.path.dirname(os.path.abspath(args.fulltext)) or ".", exist_ok=True)
        with io.open(args.fulltext, "w", encoding="utf-8") as fh:
            fh.write(fulltext)
    print(json.dumps({
        "status": "ok" if any(r["status"] in ("ok", "low_text") for r in records) else "failed",
        "files": index["stats"],
        "out": args.out, "fulltext": args.fulltext,
        "errors": [e for r in records for e in r["errors"]],
    }, ensure_ascii=False, indent=2))
    return 0 if records else 2


if __name__ == "__main__":
    sys.exit(main())
