#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""check_result.py - validate result.json against the case's output contract.

Usage:
    python check_result.py --result result.json --case /input/case.json [--out check.json]

Rules:
  * case_id must match;
  * when case.json has an output_contract, every contract field is mirrored
    (dict -> keys, list -> item names); unanswerable fields keep the key with
    an explicit null plus a null_reasons entry;
  * without a contract, the default fields in references/output-schema.md are
    required;
  * every referenced artifact must exist and be non-empty;
  * page_evidence_map entries need page/claim/locator/quote;
  * uncertainty and change_records must be lists (possibly empty but present).
"""
from __future__ import annotations

import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from ppt_common import force_utf8_stdout, write_json  # noqa: E402

DEFAULT_FIELDS = ["case_id", "status", "presentation", "page_evidence_map",
                  "speaker_notes", "render_preview", "sources", "cut_log",
                  "qa_prep", "uncertainty", "change_records"]
STATUS_OK = {"complete", "partial", "failed_input", "failed_render", "running"}


def _contract_fields(case):
    c = case.get("output_contract")
    if isinstance(c, dict):
        return list(c.keys()), "dict"
    if isinstance(c, list):
        out = []
        for item in c:
            if isinstance(item, dict) and item.get("name"):
                out.append(item["name"])
            elif isinstance(item, str):
                out.append(item)
        return out, "list"
    return None, "none"


def _check_path(findings, label, path, required=True):
    if not path:
        if required:
            findings.append({"code": "MISSING_FIELD", "field": label,
                             "message": "empty path", "severity": "error"})
        return
    if not os.path.isfile(path):
        findings.append({"code": "FILE_NOT_FOUND", "field": label, "path": path,
                         "severity": "error"})
        return
    if os.path.getsize(path) == 0:
        findings.append({"code": "FILE_EMPTY", "field": label, "path": path,
                         "severity": "error"})


def main(argv=None):
    force_utf8_stdout()
    ap = argparse.ArgumentParser(description="Validate result.json against the case contract")
    ap.add_argument("--result", required=True)
    ap.add_argument("--case", required=True)
    ap.add_argument("--out", default=None)
    args = ap.parse_args(argv)
    findings = []
    if not os.path.isfile(args.result):
        print(json.dumps({"status": "error", "reason": "RESULT_NOT_FOUND"}, ensure_ascii=False))
        return 2
    with open(args.result, "r", encoding="utf-8") as fh:
        result = json.load(fh)
    case = {}
    if os.path.isfile(args.case):
        with open(args.case, "r", encoding="utf-8") as fh:
            case = json.load(fh)

    if result.get("case_id") != case.get("case_id"):
        findings.append({"code": "CASE_ID_MISMATCH", "severity": "error",
                         "message": "result %r != case %r" % (result.get("case_id"), case.get("case_id"))})
    if result.get("status") not in STATUS_OK:
        findings.append({"code": "BAD_STATUS", "severity": "error",
                         "message": "status=%r" % result.get("status")})

    fields, shape = _contract_fields(case)
    if fields is None:
        fields = DEFAULT_FIELDS
        shape = "default"
    null_reasons = result.get("null_reasons") or {}
    for f in fields:
        if f not in result:
            findings.append({"code": "MISSING_CONTRACT_FIELD", "field": f, "severity": "error",
                             "message": "contract field absent"})
        elif result[f] is None and not null_reasons.get(f):
            findings.append({"code": "NULL_WITHOUT_REASON", "field": f, "severity": "error",
                             "message": "null but no null_reasons entry"})

    if not isinstance(result.get("uncertainty"), list):
        findings.append({"code": "BAD_TYPE", "field": "uncertainty", "severity": "error",
                         "message": "must be a list"})
    if not isinstance(result.get("change_records"), list):
        findings.append({"code": "BAD_TYPE", "field": "change_records", "severity": "error",
                         "message": "must be a list"})

    pres = result.get("presentation") or {}
    if isinstance(pres, dict):
        _check_path(findings, "presentation.deck_path", pres.get("deck_path"))
        if result.get("status") == "complete":
            _check_path(findings, "presentation.pdf_path", pres.get("pdf_path"), required=False)

    ev = result.get("page_evidence_map")
    if not isinstance(ev, list) or not ev:
        findings.append({"code": "EVIDENCE_MAP_EMPTY", "severity": "error",
                         "message": "page_evidence_map must be a non-empty list"})
    else:
        for i, e in enumerate(ev, 1):
            for k in ("page", "claim", "locator", "quote"):
                if not e.get(k):
                    findings.append({"code": "EVIDENCE_ENTRY_INCOMPLETE", "entry": i,
                                     "field": k, "severity": "error"})

    sources = result.get("sources")
    if not isinstance(sources, list) or not sources:
        findings.append({"code": "SOURCES_EMPTY", "severity": "error",
                         "message": "sources must list every input with sha256"})
    else:
        for s in sources:
            if not s.get("path") or not s.get("sha256"):
                findings.append({"code": "SOURCE_INCOMPLETE", "source": s,
                                 "severity": "error"})
            elif not os.path.isfile(s["path"]):
                findings.append({"code": "SOURCE_FILE_MISSING", "path": s["path"],
                                 "severity": "error"})

    rp = result.get("render_preview") or {}
    if isinstance(rp, dict) and rp.get("status") not in ("ok", "unavailable", None):
        findings.append({"code": "BAD_RENDER_STATUS", "severity": "error",
                         "message": "render_preview.status=%r" % rp.get("status")})

    errors = [f for f in findings if f["severity"] == "error"]
    report = {"passed": not errors, "contract_shape": shape, "contract_fields": fields,
              "findings": findings, "summary": {"errors": len(errors)}}
    if args.out:
        write_json(args.out, report)
    print(json.dumps({"passed": report["passed"], "summary": report["summary"],
                      "contract_shape": shape, "fields": len(fields),
                      "findings": findings[:10], "out": args.out}, ensure_ascii=False, indent=2))
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
