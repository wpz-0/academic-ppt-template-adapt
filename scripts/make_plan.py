# -*- coding: utf-8 -*-
"""Turn a simple line-based outline into content_plan.json (the format build_deck.py reads).

    python make_plan.py outline.txt [--out content_plan.json]

Why: an outline is shorter to write than JSON and nothing breaks when a quote contains
quotation marks. Lines:

    case_id: my-case
    short_title: Footer text                       optional footer, content pages only
    page_numbers: true
    keep_original_slides: 0, 2                    template slides to keep, optional
    uncertainty: ...                              repeatable
    limitations: ...                               repeatable

    # cover | One-sentence title of the talk      new slide, role cover
    subtitle: ...
    presenter: Name | Affiliation | 2026-12
    clone_from: 0                                  clone a template slide (optional)
    layout: Title and Content                      optional layout name or index
    - bullet one                                  repeatable
    body_para: one paragraph (instead of bullets)
    figure: path | Fig. 1 | caption | p.5, Fig. 1 | contain
    figure: path2 | Fig. 2 | caption | p.6, Fig. 2     (2 or more -> side by side)
    table: {"header": ["A", "B"], "rows": [["1", "2"]]}
    columns: [{"heading": "Base", "bullets": ["x"]}, {"heading": "Ours", "bullets": ["y"]}]
    takeaway: one-line conclusion strip
    notes: what to say                             repeatable, joined with a space
    ev: claim | p.5, Fig. 1 | original sentence   evidence locator (repeatable)
    ev: claim | p.5 | quote | inferred            optional 4th field = confidence

    ## figure | Claim supported by two charts      new slide: role | title
    ...

Rules: a slide starts with '#' (cover) or '##' (role | title); everything else is
'key: value', '- bullet' or a comment line starting with '//'. Values that start with
'[' or '{' are read as JSON. The file is validated with the same rules as the builder;
errors are reported with line numbers and nothing is written until they are fixed.
"""
import argparse
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402
from build_deck import ROLES, validate_plan  # noqa: E402

TOP = {"case_id", "short_title", "page_numbers", "keep_original_slides", "uncertainty", "limitations"}
ALIAS = {"fig": "figure", "ev": "evidence", "keep": "keep_original_slides", "footnote": "uncertainty"}
# keys whose repeated lines are joined into one text (space separated)
APPEND = {"notes", "body_para", "takeaway", "subtitle"}
JSON_KEYS = {"table", "columns", "replace", "extra", "bullets"}


def typed(value):
    v = value.strip()
    if v[:1] in "[{":
        return json.loads(v)  # raises ValueError -> reported with the line number
    if v.lower() in ("true", "false"):
        return v.lower() == "true"
    if v.isdigit():
        return int(v)
    return v


def parse(text):
    plan, errors, cur = {}, [], None
    for n, raw in enumerate(text.splitlines(), 1):
        s = raw.strip()
        if not s or s.startswith("//"):
            continue
        if s.startswith("## ") or s.startswith("# "):
            head = s[3:] if s.startswith("## ") else s[2:]
            if s.startswith("## ") and "|" in head:
                role, title = (x.strip() for x in head.split("|", 1))
                if role not in ROLES:
                    errors.append("line %d: unknown role '%s' (use %s)" % (n, role, sorted(ROLES)))
            elif s.startswith("# ") and "|" in head:   # '# cover | title'
                role, title = (x.strip() for x in head.split("|", 1))
                if role != "cover":
                    errors.append("line %d: '# ...' is the cover slide; use '## %s | ...' instead" % (n, role))
            else:
                role, title = ("cover", head.strip()) if s.startswith("# ") else ("content", head.strip())
            if not title:
                errors.append("line %d: the slide needs a title" % n)
            cur = {"role": role, "title": title}
            plan.setdefault("slides", []).append(cur)
            continue
        if s.startswith("- "):
            if cur is None:
                errors.append("line %d: a bullet before the first slide" % n)
            else:
                cur.setdefault("bullets", []).append(s[2:].strip())
            continue
        m = re.match(r"([A-Za-z_]+)\s*:\s*(.*)$", s)
        if not m:
            errors.append("line %d: not understood; use 'key: value', '- bullet' or '## role | title'" % n)
            continue
        key, value = ALIAS.get(m.group(1), m.group(1)), m.group(2).strip()
        try:
            val = typed(value)
        except ValueError:
            errors.append("line %d: '%s' is not valid JSON" % (n, key))
            continue
        if key in TOP:
            if cur is not None and key not in ("uncertainty", "limitations"):
                errors.append("line %d: '%s' belongs before the first slide" % (n, key))
            if key in ("uncertainty", "limitations"):
                plan.setdefault(key, []).append(val)
            elif key == "keep_original_slides":
                plan[key] = [int(x) for x in re.split(r"[,\s]+", str(val)) if x] if not isinstance(val, int) else [val]
            else:
                plan[key] = val
            continue
        if cur is None:
            errors.append("line %d: '%s' before the first slide" % (n, key))
            continue
        if key == "evidence":
            parts = [p.strip() for p in value.split("|")]
            if len(parts) < 2 or not parts[0] or not parts[1]:
                errors.append("line %d: ev needs 'claim | source'" % n)
                continue
            item = {"claim": parts[0], "source": parts[1],
                    "quote": parts[2] if len(parts) > 2 and parts[2] else ""}
            if len(parts) > 3 and parts[3]:
                item["confidence"] = parts[3]
            cur.setdefault("evidence", []).append(item)
        elif key == "presenter":
            for k, v in zip(("presenter", "affiliation", "date"), [p.strip() for p in value.split("|")]):
                if v:
                    cur[k] = v
        elif key == "figure":
            parts = [p.strip() for p in value.split("|")]
            if not parts[0]:
                errors.append("line %d: figure needs a path" % n)
                continue
            fig = {"path": parts[0]}
            for k, v in zip(("fig_id", "caption", "source", "fit"), parts[1:]):
                if v:
                    fig[k] = v
            if "fit" in fig and fig["fit"] not in ("contain", "fill"):
                errors.append("line %d: fit must be 'contain' or 'fill'" % n)
            if cur.get("figure"):
                cur["figures"] = [cur.pop("figure")]
            if cur.get("figures"):
                cur["figures"].append(fig)
            else:
                cur["figure"] = fig
        elif key in APPEND and key in cur:
            cur[key] = str(cur[key]) + " " + str(val)
        elif key in JSON_KEYS and not isinstance(val, (list, dict)):
            errors.append("line %d: '%s' must be a JSON list or object" % (n, key))
        else:
            cur[key] = val
    return plan, errors


def finish(plan):
    for i, s in enumerate(plan.get("slides") or [], 1):
        s.setdefault("id", "s%02d" % i)
    if plan.get("short_title"):
        plan["deck"] = dict(plan.get("deck") or {}, short_title=plan.pop("short_title"))
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outline")
    ap.add_argument("--out", help="default: content_plan.json next to the outline")
    a = ap.parse_args()
    src = Path(a.outline)
    plan, errors = parse(C.read_text(src))
    plan = finish(plan)
    errors = errors + ["%s: %s" % (src.name, e) for e in validate_plan(plan)]
    if errors:
        print("OUTLINE_INVALID (%d problem%s):" % (len(errors), "" if len(errors) == 1 else "s"))
        for e in errors:
            print("  - " + e)
        sys.exit(2)
    target = Path(a.out) if a.out else src.with_name("content_plan.json")
    C.save_json(plan, target)
    roles = {}
    for s in plan["slides"]:
        roles[s["role"]] = roles.get(s["role"], 0) + 1
    print("PLAN %d slides -> %s" % (len(plan["slides"]), target))
    print("  roles: %s" % ", ".join("%s=%d" % kv for kv in sorted(roles.items())))
    for s in plan["slides"]:
        notes = []
        if s["role"] not in ("cover", "ending") and not s.get("evidence"):
            notes.append("no evidence locator")
        if not s.get("notes"):
            notes.append("no speaker notes")
        if notes:
            print("  %s (%s): %s" % (s["id"], s["role"], "; ".join(notes)))


if __name__ == "__main__":
    main()
