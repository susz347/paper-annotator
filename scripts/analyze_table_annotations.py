#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Analyze page-by-page annotation documents (screenshot-left / commentary-right tables).

This targets the annotation format actually used in the user's samples:
a 2-column table where the left cell holds a page screenshot (no text) and the
right cell holds commentary structured by full-width pipe headings (｜小标题).

Outputs
-------
<stem>.cells.json   one record per annotation cell
style.json          aggregate style statistics

Usage
-----
python analyze_table_annotations.py a.docx b.docx ... --out-dir samples_analysis
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import Counter, defaultdict

from docx import Document
from docx.oxml.ns import qn

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

HEAD_RE = re.compile(r"^\s*[｜|]\s*(.{1,24}?)\s*$")
PAGE_LABEL_RE = re.compile(r"^\s*(?:p\.?\s*|P)(\d{1,3})\b", re.IGNORECASE)
CJK_RE = re.compile(r"[\u3400-\u9fff]")
EN_WORD_RE = re.compile(r"[A-Za-z][A-Za-z0-9\-\.]{2,}")
QUESTION_RE = re.compile(r"[?？]")

# markers that signal reviewer voice rather than extraction of the paper's content
CRITIQUE_MARKERS = [
    "批注", "我的评价", "评价", "质疑", "疑问", "Q", "问题", "缺点", "短板", "不足",
    "改进方向", "想法", "为什么", "是否", "但是", "但", "不过", "存疑", "没回答",
    "没有回答", "值得学", "借鉴", "可借鉴", "启发", "结论", "总体评价",
]
EXTRACT_MARKERS = [
    "摘要", "背景", "方法", "流程", "公式", "式", "图", "表", "算法", "定理",
    "符号", "设定", "相关工作", "实验", "指标", "数据集", "模型", "超参", "贡献",
]
EN_STOP = {
    "the", "and", "for", "with", "that", "this", "from", "are", "was", "were",
    "has", "have", "not", "but", "can", "will", "into", "than", "then", "its",
}


# --------------------------------------------------------------------------- #
# cell text extraction
# --------------------------------------------------------------------------- #

def cell_lines(cell):
    """Paragraph texts of a cell, preserving line structure."""
    out = []
    for p in cell.paragraphs:
        t = "".join(r.text for r in p.runs).strip()
        out.append(t)
    while out and not out[-1]:
        out.pop()
    return out


def iter_annotation_cells(doc):
    """Yield (table_index, row_index, cell_index, lines) for commentary cells."""
    for ti, tbl in enumerate(doc.tables):
        for ri, row in enumerate(tbl.rows):
            cells = row.cells
            texts = [cell_lines(c) for c in cells]
            # skip header rows and tables that are not annotation tables
            nonempty = [(i, t) for i, t in enumerate(texts) if any(t)]
            if not nonempty:
                continue
            # merged cells repeat the same text in adjacent columns -> dedupe
            seen, uniq = set(), []
            for i, t in nonempty:
                key = "\n".join(t)
                if key in seen:
                    continue
                seen.add(key)
                uniq.append((i, t))
            # an annotation cell is a text cell with >= 1 pipe heading or >= 40 chars
            for i, t in uniq:
                joined = "\n".join(t)
                if len(joined) < 40:
                    continue
                if not any(HEAD_RE.match(x) for x in t) and len(joined) < 120:
                    continue
                yield ti, ri, i, t


# --------------------------------------------------------------------------- #
# per-cell analysis
# --------------------------------------------------------------------------- #

def split_sections(lines):
    """-> (page_label, [(heading, [body lines])])"""
    page_label = None
    sections = []
    cur_head, cur_body = None, []
    for ln in lines:
        if not ln.strip():
            continue
        m = HEAD_RE.match(ln)
        if m:
            if cur_head is not None:
                sections.append((cur_head, cur_body))
            cur_head, cur_body = m.group(1).strip().lstrip("｜| "), []
            continue
        if cur_head is None:
            m2 = PAGE_LABEL_RE.match(ln)
            if m2 and page_label is None and len(ln) < 60:
                page_label = ln.strip()
                continue
            # leading unlabeled text belongs to an implicit section
            cur_head, cur_body = "", [ln]
        else:
            cur_body.append(ln)
    if cur_head is not None:
        sections.append((cur_head, cur_body))
    return page_label, sections


def voice_of(heading, body):
    h = heading or ""
    blob = h + " " + " ".join(body)
    for m in CRITIQUE_MARKERS:
        if m in h:
            return "reviewer"
    if QUESTION_RE.search(blob):
        return "reviewer"
    for m in EXTRACT_MARKERS:
        if m in h:
            return "extract"
    return "extract" if not h else "other"


def analyze_cell(lines, doc_name, ti, ri, ci):
    page_label, sections = split_sections(lines)
    rec = {
        "doc": doc_name,
        "table": ti, "row": ri, "cell": ci,
        "page_label": page_label,
        "n_sections": len(sections),
        "sections": [],
    }
    total = 0
    voices = Counter()
    for head, body in sections:
        text = " ".join(body).strip()
        total += len(head) + len(text)
        v = voice_of(head, body)
        voices[v] += 1
        rec["sections"].append({
            "heading": head,
            "chars": len(text),
            "voice": v,
            "has_question": bool(QUESTION_RE.search(head + text)),
            "text": text,
        })
    rec["chars"] = total
    rec["voices"] = dict(voices)
    rec["has_question"] = any(s["has_question"] for s in rec["sections"])
    rec["headings"] = [s["heading"] for s in rec["sections"] if s["heading"]]
    return rec


# --------------------------------------------------------------------------- #
# aggregate
# --------------------------------------------------------------------------- #

def aggregate(records, per_doc):
    cells = [r for r in records]
    heads = Counter()
    for r in cells:
        for h in r["headings"]:
            heads[h] += 1

    sec_chars = [s["chars"] for r in cells for s in r["sections"]]
    reviewer_secs = sum(1 for r in cells for s in r["sections"] if s["voice"] == "reviewer")
    extract_secs = sum(1 for r in cells for s in r["sections"] if s["voice"] == "extract")
    total_secs = sum(r["n_sections"] for r in cells)

    en = Counter()
    cjk = Counter()
    for r in cells:
        for s in r["sections"]:
            for w in EN_WORD_RE.findall(s["text"]):
                if w.lower() not in EN_STOP:
                    en[w] += 1
            for m in re.findall(r"[\u3400-\u9fff]{2,4}", s["text"]):
                cjk[m] += 1

    all_text = " ".join(s["text"] for r in cells for s in r["sections"])
    cjk_ratio = len(CJK_RE.findall(all_text)) / max(len(all_text), 1)

    return {
        "n_docs": len(per_doc),
        "cells_per_doc": per_doc,
        "n_cells": len(cells),
        "sections_total": total_secs,
        "sections_per_cell_mean": round(total_secs / max(len(cells), 1), 2),
        "cell_chars": {
            "mean": round(sum(r["chars"] for r in cells) / max(len(cells), 1), 1),
            "median": sorted(r["chars"] for r in cells)[len(cells) // 2] if cells else 0,
            "min": min((r["chars"] for r in cells), default=0),
            "max": max((r["chars"] for r in cells), default=0),
        },
        "section_chars": {
            "mean": round(sum(sec_chars) / max(len(sec_chars), 1), 1),
            "median": sorted(sec_chars)[len(sec_chars) // 2] if sec_chars else 0,
            "max": max(sec_chars, default=0),
        },
        "voice_split": {
            "reviewer": reviewer_secs,
            "extract": extract_secs,
            "other": total_secs - reviewer_secs - extract_secs,
            "reviewer_ratio": round(reviewer_secs / max(total_secs, 1), 3),
        },
        "cells_with_question": sum(1 for r in cells if r["has_question"]),
        "cells_with_question_ratio": round(
            sum(1 for r in cells if r["has_question"]) / max(len(cells), 1), 3),
        "page_labels_present": sum(1 for r in cells if r["page_label"]),
        "heading_vocab": dict(heads.most_common(60)),
        "heading_vocab_size": len(heads),
        "language_cjk_ratio": round(cjk_ratio, 3),
        "lexicon_en": dict(en.most_common(40)),
        "lexicon_cjk": dict(cjk.most_common(40)),
        "bold_markers_used": bool(re.search(r"\*\*[^*]{2,40}\*\*", all_text)),
    }


def narrative(doc):
    """Keep lecture order and object counts separate from dense table statistics."""
    from docx.text.paragraph import Paragraph
    nodes=[]
    after=False
    last_table=max((j for j,x in enumerate(doc._element.body) if x.tag==qn("w:tbl")),default=-1)
    for idx,child in enumerate(doc._element.body):
        if idx==last_table:
            after=True
        if child.tag!=qn("w:p"):
            continue
        paragraph=Paragraph(child,doc)
        for i,line in enumerate(paragraph.text.splitlines()):
            if line.strip():
                nodes.append({"zone":"lesson" if after else "intro","paragraph":idx,
                              "line":i,"text":line.strip(),"chars":len(line.strip())})
        for obj in child.xpath(".//w:drawing|.//w:pict|.//m:oMath"):
            nodes.append({"zone":"lesson" if after else "intro","object":"math" if obj.tag==qn("m:oMath") else "image",
                          "paragraph":idx})
    return {"items":nodes,"stats":{zone:{"images":sum(x.get("object")=="image" for x in nodes if x["zone"]==zone),
                                        "math":sum(x.get("object")=="math" for x in nodes if x["zone"]==zone),
                                        "chars":sum(x.get("chars",0) for x in nodes if x["zone"]==zone)}
                                   for zone in ("intro","lesson")}}

def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("docx", nargs="+")
    ap.add_argument("--out-dir", default="samples_analysis")
    args = ap.parse_args(argv)

    out_dir = os.path.abspath(args.out_dir)
    os.makedirs(out_dir, exist_ok=True)

    records, per_doc, narratives = [], {}, {}
    for path in args.docx:
        if not os.path.exists(path):
            print(f"[warn] missing {path}", file=sys.stderr)
            continue
        name = os.path.basename(path)
        doc = Document(path)
        recs = [analyze_cell(lines, name, ti, ri, ci)
                for ti, ri, ci, lines in iter_annotation_cells(doc)]
        per_doc[name] = len(recs)
        records.extend(recs)
        stem = os.path.splitext(name)[0]
        analysis = narrative(doc)
        narratives[name] = analysis["stats"]
        with open(os.path.join(out_dir, f"{stem}.narrative.json"),"w",encoding="utf-8") as f:
            json.dump(analysis,f,ensure_ascii=False,indent=2)
        with open(os.path.join(out_dir, f"{stem}.cells.json"), "w", encoding="utf-8") as f:
            json.dump(recs, f, ensure_ascii=False, indent=2)

    style = aggregate(records, per_doc)
    style["outside_tables"] = narratives
    with open(os.path.join(out_dir, "table_style.json"), "w", encoding="utf-8") as f:
        json.dump(style, f, ensure_ascii=False, indent=2)

    print(json.dumps({
        "out_dir": out_dir,
        "n_docs": style["n_docs"],
        "cells_per_doc": style["cells_per_doc"],
        "n_cells": style["n_cells"],
        "cell_chars": style["cell_chars"],
        "sections_per_cell_mean": style["sections_per_cell_mean"],
        "voice_split": style["voice_split"],
        "cells_with_question_ratio": style["cells_with_question_ratio"],
        "heading_vocab_top20": dict(list(style["heading_vocab"].items())[:20]),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
