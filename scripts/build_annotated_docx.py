#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Build a Word document with native comments from a PDF paper + an annotation plan.

Inputs
------
--structure  <stem>.structure.json  from extract_pdf.py
--plan       annotations.json       authored against block IDs
--out        output.docx

Plan schema
-----------
{
  "author":   "Reviewer",
  "initials": "R",
  "annotations": [
    {"target": "P012", "text": "comment on the whole block"},
    {"target": "P012", "quote": "exact substring", "text": "anchored to that substring"},
    {"target": ["P012", "P014"], "text": "spans both blocks"},
    {"target": "P012", "text": "line1\nline2", "reply_to": 0}
  ]
}

Guarantees
----------
- Original text is copied verbatim from the PDF extraction; nothing is rewritten.
- A comment whose `quote` cannot be located falls back to anchoring the whole block,
  and the fallback is reported (never silently dropped).
- Unknown target IDs are reported, never silently skipped.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import defaultdict

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

BODY_FONT = "Times New Roman"
CJK_FONT = "宋体"
MONO_FONT = "Consolas"


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #

def set_run_fonts(run, latin=BODY_FONT, cjk=CJK_FONT):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rf)
    rf.set(qn("w:ascii"), latin)
    rf.set(qn("w:hAnsi"), latin)
    rf.set(qn("w:eastAsia"), cjk)


def add_runs(paragraph, text, *, bold=False, italic=False, size=10.5, color=None):
    run = paragraph.add_run(text)
    set_run_fonts(run)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run


def locate(text, quote, occurrence=1):
    """Find `quote` in `text`, tolerating whitespace differences.

    Returns (start, end) indices into the ORIGINAL text, or None.
    """
    idx = -1
    for _ in range(max(1, occurrence)):
        idx = text.find(quote, idx + 1)
        if idx < 0:
            break
    if idx >= 0:
        return idx, idx + len(quote)

    # whitespace-insensitive fallback with an index map back to the original
    norm_chars, mapping = [], []
    prev_space = False
    for i, ch in enumerate(text):
        if ch.isspace():
            if not prev_space:
                norm_chars.append(" ")
                mapping.append(i)
            prev_space = True
        else:
            norm_chars.append(ch)
            mapping.append(i)
            prev_space = False
    norm = "".join(norm_chars)
    q = re.sub(r"\s+", " ", quote).strip()
    nidx = -1
    for _ in range(max(1, occurrence)):
        nidx = norm.find(q, nidx + 1)
        if nidx < 0:
            return None
    start = mapping[nidx]
    end = mapping[min(nidx + len(q) - 1, len(mapping) - 1)] + 1
    return start, end


def split_paragraph_by_quotes(paragraph, text, spans):
    """Rebuild `paragraph` so every (start, end) span owns whole runs.

    `spans` is a list of (start, end, key). Returns {key: run}.
    """
    spans = sorted(spans, key=lambda s: (s[0], s[1]))
    # drop spans overlapping an earlier one
    kept, last_end = [], -1
    for s in spans:
        if s[0] >= last_end:
            kept.append(s)
            last_end = s[1]
    if not kept:
        return {}

    for r in list(paragraph.runs):
        r._element.getparent().remove(r._element)

    anchors = {}
    cursor = 0
    for start, end, key in kept:
        if start > cursor:
            add_runs(paragraph, text[cursor:start])
        anchors[key] = add_runs(paragraph, text[start:end])
        cursor = end
    if cursor < len(text):
        add_runs(paragraph, text[cursor:])
    return anchors


# --------------------------------------------------------------------------- #
# document construction
# --------------------------------------------------------------------------- #

def build(structure, plan, out_path, keep_figures=True):
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = BODY_FONT
    style.font.size = Pt(10.5)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), CJK_FONT)

    author = plan.get("author", "") or ""
    initials = plan.get("initials", "") or (author[:1].upper() if author else "")

    blocks = {b["id"]: b for b in structure["blocks"]}
    order = [b["id"] for b in structure["blocks"]]

    para_runs = {}     # block id -> list of runs
    para_objs = {}

    for bid in order:
        b = blocks[bid]
        kind = b["kind"]

        if kind == "title":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(6)
            add_runs(p, b["text"], bold=True, size=16)
            para_runs[bid] = list(p.runs)
            para_objs[bid] = p

        elif kind == "heading":
            lvl = min(max(int(b.get("level", 1)), 1), 4)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12 if lvl == 1 else 9)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            add_runs(p, b["text"], bold=True, size={1: 14, 2: 12.5, 3: 11.5, 4: 11}[lvl])
            para_runs[bid] = list(p.runs)
            para_objs[bid] = p

        elif kind == "figure":
            if not keep_figures:
                continue
            img = b.get("image")
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(2)
            if img and os.path.exists(os.path.join(os.path.dirname(structure["__path__"]), img)):
                p.add_run().add_picture(
                    os.path.join(os.path.dirname(structure["__path__"]), img), width=Pt(400))
                para_runs[bid] = []
            else:
                add_runs(p, "[figure]", italic=True, size=9, color=(0x80, 0x80, 0x80))
                para_runs[bid] = list(p.runs)
            para_objs[bid] = p

        elif kind == "table":
            rows = b.get("rows") or []
            if not rows:
                p = doc.add_paragraph()
                add_runs(p, "[table]", italic=True, size=9, color=(0x80, 0x80, 0x80))
                para_runs[bid] = list(p.runs)
                para_objs[bid] = p
                continue
            ncol = max(len(r) for r in rows)
            tbl = doc.add_table(rows=0, cols=ncol)
            tbl.style = "Table Grid"
            first_runs = []
            for ri, row in enumerate(rows):
                cells = tbl.add_row().cells
                for ci in range(ncol):
                    val = row[ci] if ci < len(row) else ""
                    cell_p = cells[ci].paragraphs[0]
                    cell_p.paragraph_format.space_after = Pt(1)
                    r = add_runs(cell_p, val, bold=(ri == 0), size=8.5)
                    if ri == 0 and ci == 0:
                        first_runs.append(r)
            para_runs[bid] = first_runs
            para_objs[bid] = None

        else:  # para / caption / meta
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.25
            if kind == "caption":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                add_runs(p, b["text"], size=9, color=(0x44, 0x44, 0x44))
            elif kind == "meta":
                add_runs(p, b["text"], italic=True, size=9.5, color=(0x55, 0x55, 0x55))
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                add_runs(p, b["text"])
            para_runs[bid] = list(p.runs)
            para_objs[bid] = p

    # ---------------- pass 1: isolate every quote into its own run ----------------
    # Must happen before any comment is attached: rebuilding a paragraph that
    # already carries comment ranges would destroy those anchors.
    report = {"placed": [], "fallback": [], "unknown_target": [], "empty_text": []}
    annotations = plan.get("annotations", [])
    quote_anchor = {}                       # annotation index -> Run

    pending = defaultdict(list)             # block id -> [(ann index, quote, occurrence)]
    for i, ann in enumerate(annotations):
        quote = ann.get("quote")
        target = ann.get("target")
        ids = target if isinstance(target, list) else [target]
        ids = [t for t in ids if t]
        if not quote or len(ids) != 1:
            continue
        bid = ids[0]
        if bid not in blocks or para_objs.get(bid) is None:
            continue
        pending[bid].append((i, quote, int(ann.get("occurrence", 1) or 1)))

    for bid, items in pending.items():
        p = para_objs[bid]
        full = "".join(r.text for r in p.runs)
        spans = []
        for i, quote, occ in items:
            loc = locate(full, quote, occ)
            if loc is None:
                report["fallback"].append({
                    "index": i, "target": bid, "quote": quote[:60],
                    "reason": "quote not found in block; anchored whole block"})
            else:
                spans.append((loc[0], loc[1], i))
        if spans:
            quote_anchor.update(split_paragraph_by_quotes(p, full, spans))
            para_runs[bid] = list(p.runs)

    # ---------------- pass 2: attach comments ----------------
    for i, ann in enumerate(annotations):
        text = (ann.get("text") or "").strip()
        target = ann.get("target")
        if not text:
            report["empty_text"].append({"index": i, "target": target})
            continue

        ids = target if isinstance(target, list) else [target]
        ids = [t for t in ids if t]
        missing = [t for t in ids if t not in blocks]
        if missing:
            report["unknown_target"].append({"index": i, "missing": missing, "text": text[:60]})
            continue
        if not ids:
            report["unknown_target"].append({"index": i, "missing": [], "text": text[:60]})
            continue

        quote = ann.get("quote")
        anchor_runs = None
        if i in quote_anchor:
            anchor_runs = [quote_anchor[i]]

        if anchor_runs is None:
            anchor_runs = []
            for bid in ids:
                anchor_runs.extend(para_runs.get(bid) or [])
        anchor_runs = [r for r in anchor_runs if r is not None]

        if not anchor_runs:
            report["fallback"].append(
                {"index": i, "target": ids, "reason": "no anchorable run (empty/figure block)"})
            continue

        comment = doc.add_comment(anchor_runs, text=text, author=author, initials=initials)
        report["placed"].append({
            "index": i,
            "comment_id": comment.comment_id,
            "target": ids,
            "anchored_quote": quote[:80] if quote else None,
            "chars": len(text),
        })

    doc.save(out_path)
    return report


def verify(path, expected):
    """Reopen the saved file and confirm comment count + integrity."""
    doc = Document(path)
    got = list(doc.comments)
    return {
        "file": path,
        "comments_written": len(got),
        "comments_expected": expected,
        "ok": len(got) == expected,
        "empty_comments": [c.comment_id for c in got if not (c.text or "").strip()],
        "authors": sorted({c.author for c in got}),
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build annotated docx from structure + plan.")
    ap.add_argument("--structure", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--no-figures", action="store_true")
    ap.add_argument("--report", default=None, help="write JSON report here")
    args = ap.parse_args(argv)

    with open(args.structure, encoding="utf-8") as f:
        structure = json.load(f)
    structure["__path__"] = os.path.abspath(args.structure)
    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)

    out = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)

    report = build(structure, plan, out, keep_figures=not args.no_figures)
    report["verification"] = verify(out, len(report["placed"]))
    report["blocks_total"] = len(structure["blocks"])
    report["blocks_annotated"] = len({t for p in report["placed"] for t in p["target"]})

    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)

    print(json.dumps({
        "out": out,
        "placed": len(report["placed"]),
        "fallback": report["fallback"],
        "unknown_target": report["unknown_target"],
        "empty_text": report["empty_text"],
        "blocks_annotated": report["blocks_annotated"],
        "blocks_total": report["blocks_total"],
        "verification": report["verification"],
    }, ensure_ascii=False, indent=2))

    if not report["verification"]["ok"]:
        sys.exit(2)


if __name__ == "__main__":
    main()
