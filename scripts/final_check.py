#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""final_check.py - one-command acceptance gate for the whole deliverable.

Usage:
    python final_check.py --deck deck.pptx --template template.pptx \
        --pdf previews/deck.pdf --previews previews/ \
        --outline outline.json --fulltext materials_fulltext.txt \
        --result result.json --case /input/case.json \
        [--figures-index figures_index.json] [--out final_check.json]

Runs check_deck.py, verify_evidence.py and check_result.py with the same
interpreter, aggregates their JSON, and exits 0 only when all three pass.
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, write_json  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))


def _run(script, args):
    cmd = [sys.executable, os.path.join(HERE, script)] + args
    r = subprocess.run(cmd, capture_output=True, text=True)
    out = None
    try:
        out = json.loads(r.stdout)
    except Exception:  # noqa: BLE001
        out = {"raw": (r.stdout or "")[-500:], "stderr": (r.stderr or "")[-500:]}
    return {"returncode": r.returncode, "result": out}


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Run all acceptance checks")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--previews", default=None)
    ap.add_argument("--outline", required=True)
    ap.add_argument("--fulltext", required=True)
    ap.add_argument("--result", required=True)
    ap.add_argument("--case", required=True)
    ap.add_argument("--figures-index", default=None)
    ap.add_argument("--out", default=None)
    args = ap.parse_args(argv)

    deck_args = [args.deck, "--out", os.path.join(os.path.dirname(os.path.abspath(args.deck)) or ".",
                                                  "check_report.json")]
    if args.template:
        deck_args += ["--template", args.template]
    if args.pdf:
        deck_args += ["--pdf", args.pdf]
    if args.previews:
        deck_args += ["--previews", args.previews]
    ev_args = ["--outline", args.outline, "--fulltext", args.fulltext,
               "--out", os.path.join(os.path.dirname(os.path.abspath(args.outline)) or ".",
                                     "evidence_report.json")]
    if args.figures_index:
        ev_args += ["--figures-index", args.figures_index]
    res_args = ["--result", args.result, "--case", args.case]

    report = {
        "check_deck": _run("check_deck.py", deck_args),
        "verify_evidence": _run("verify_evidence.py", ev_args),
        "check_result": _run("check_result.py", res_args),
    }
    report["passed"] = all(v["returncode"] == 0 for v in report.values() if isinstance(v, dict))
    if args.out:
        write_json(args.out, report)
    print(json.dumps({
        "passed": report["passed"],
        "check_deck": report["check_deck"]["returncode"],
        "verify_evidence": report["verify_evidence"]["returncode"],
        "check_result": report["check_result"]["returncode"],
        "out": args.out,
    }, ensure_ascii=False, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
