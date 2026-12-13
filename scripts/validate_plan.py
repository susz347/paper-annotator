#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Validate an annotation plan against a paper structure before building the docx.

Checks
------
- every target block ID exists
- every `quote` actually occurs in its target block
- comment text is non-empty, no placeholder/TODO left behind
- comment length stays within the learned style band (from style.json, if given)
- coverage: how many blocks / sections receive at least one comment
- duplication: identical comments on the same target

Usage
-----
python validate_plan.py --structure s.json --plan p.json [--style style.json] [--strict]
Exit code 0 = usable, 1 = blocking errors, 2 = warnings only with --strict.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys

PLACEHOLDER = re.compile(r"(TODO|TBD|FIXME|xxx|待补|占位|\[\s*\]|lorem)", re.IGNORECASE)


def load(p):
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--structure", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--style", default=None)
    ap.add_argument("--strict", action="store_true", help="treat warnings as failures")
    args = ap.parse_args(argv)

    structure = load(args.structure)
    plan = load(args.plan)
    style = load(args.style) if args.style and os.path.exists(args.style) else None

    blocks = {b["id"]: b for b in structure["blocks"]}
    errors, warnings = [], []

    anns = plan.get("annotations", [])
    if not anns:
        errors.append("plan contains no annotations")

    seen = set()
    touched = set()
    lengths = []

    for i, ann in enumerate(anns):
        text = (ann.get("text") or "").strip()
        target = ann.get("target")
        ids = target if isinstance(target, list) else [target]
        ids = [t for t in ids if t]

        if not text:
            errors.append(f"[{i}] empty comment text (target={target})")
            continue
        if PLACEHOLDER.search(text):
            errors.append(f"[{i}] placeholder text left in comment: {text[:40]!r}")
        if not ids:
            errors.append(f"[{i}] no target")
            continue

        for bid in ids:
            if bid not in blocks:
                errors.append(f"[{i}] unknown target {bid!r}")
        if any(bid not in blocks for bid in ids):
            continue

        touched.update(ids)
        lengths.append(len(text))

        quote = ann.get("quote")
        if quote and len(ids) == 1:
            body = blocks[ids[0]].get("text") or ""
            if quote not in body and re.sub(r"\s+", " ", quote) not in re.sub(r"\s+", " ", body):
                warnings.append(f"[{i}] quote not found in {ids[0]}: {quote[:50]!r} "
                                f"(will fall back to whole block)")
            occ = int(ann.get("occurrence", 1) or 1)
            if occ > 1 and body.count(quote) < occ:
                warnings.append(f"[{i}] occurrence={occ} but quote appears "
                                f"{body.count(quote)}x in {ids[0]}")

        key = (tuple(ids), text)
        if key in seen:
            warnings.append(f"[{i}] duplicate comment on {ids}: {text[:40]!r}")
        seen.add(key)

    # ---- style band ----
    if style and lengths:
        med = style.get("length_chars", {}).get("median") or 0
        mx = style.get("length_chars", {}).get("max") or 0
        if med:
            hi = max(mx * 1.5, med * 3)
            for i, ln in enumerate(lengths):
                if ln > hi:
                    warnings.append(f"comment #{i} is {ln} chars; sample style median is "
                                    f"{med} (max {mx}). Likely too verbose.")

    # ---- coverage ----
    total = len(blocks)
    annotated = len(touched)
    kinds = {}
    for bid in touched:
        k = blocks[bid]["kind"]
        kinds[k] = kinds.get(k, 0) + 1

    result = {
        "annotations": len(anns),
        "blocks_total": total,
        "blocks_annotated": annotated,
        "coverage": round(annotated / total, 3) if total else 0,
        "annotated_kinds": kinds,
        "comment_len_median": sorted(lengths)[len(lengths) // 2] if lengths else 0,
        "errors": errors,
        "warnings": warnings,
        "ok": not errors,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))

    if errors:
        return 1
    if warnings and args.strict:
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
