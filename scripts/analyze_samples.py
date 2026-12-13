#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extract comment style signals from already-annotated .docx samples.

For every comment it recovers:
  - comment text, author, initials
  - the exact anchored (highlighted) text span, if the anchor is recoverable
  - the full paragraph containing the anchor
  - heading context (nearest preceding heading-style / bold / numbered paragraph)
  - position of the anchor inside the document (relative index)

Output
------
<stem>.comments.json   one record per comment
<stem>.style.json      aggregate style statistics (counts, lengths, openings, lexicon)

Usage
-----
python analyze_samples.py a.docx b.docx ... --out-dir samples_analysis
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

CJK = re.compile(r"[\u3400-\u9fff\u3040-\u30ff\uac00-\ud7af]")
EN_STOP = {
    "the", "a", "an", "of", "and", "or", "to", "in", "for", "is", "are", "this", "that",
    "with", "on", "as", "by", "it", "be", "we", "you", "they", "from", "at", "which",
    "can", "should", "would", "could", "not", "but", "if", "so", "than", "then", "its",
}
SECTION_WORDS = re.compile(
    r"^(abstract|introduction|background|related work|preliminaries|method(?:s|ology)?|"
    r"approach|architecture|model|experiments?|evaluation|results|discussion|analysis|"
    r"ablations?|limitations?|conclusion|conclusions|future work|references|appendix)\b",
    re.IGNORECASE,
)
NUMBERED = re.compile(r"^(\d{1,2}(?:\.\d{1,2}){0,3}|[IVX]{1,5}|[A-H])[\.\s]\s*\S")
QUESTION_MARK = re.compile(r"[?？]")


# --------------------------------------------------------------------------- #
# document model
# --------------------------------------------------------------------------- #

def para_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t"))).strip()


def para_is_heading(p_el) -> bool:
    style = p_el.find(qn("w:pPr"))
    if style is not None:
        ps = style.find(qn("w:pStyle"))
        if ps is not None:
            v = ps.get(qn("w:val")) or ""
            if re.search(r"heading|title|subtitle", v, re.IGNORECASE):
                return True
    txt = para_text(p_el)
    if not txt or len(txt) > 120:
        return False
    if NUMBERED.match(txt) and len(txt) <= 90:
        return True
    if SECTION_WORDS.match(txt) and len(txt) <= 60:
        return True
    # bold-only short paragraph
    runs = p_el.findall(qn("w:r"))
    if runs and len(txt) <= 70:
        bold = 0
        total = 0
        for r in runs:
            rpr = r.find(qn("w:rPr"))
            if rpr is not None and rpr.find(qn("w:b")) is not None:
                bold += len("".join(t.text or "" for t in r.iter(qn("w:t"))))
            total += len("".join(t.text or "" for t in r.iter(qn("w:t"))))
        if total and bold / total > 0.8:
            return True
    return False


def build_doc_model(doc):
    """Ordered list of paragraphs with text + heading flag, plus comment anchor ranges."""
    body = doc.element.body
    paras = []
    for idx, p_el in enumerate(body.iter(qn("w:p"))):
        txt = para_text(p_el)
        paras.append({
            "index": idx,
            "text": txt,
            "is_heading": para_is_heading(p_el),
            "element": p_el,
        })
    return paras


def anchors_by_comment_id(doc):
    """Walk body XML in document order, tracking comment range start/end per id."""
    starts, ends, refs = {}, {}, {}
    for el in doc.element.body.iter():
        tag = el.tag
        if tag == qn("w:commentRangeStart"):
            starts[el.get(qn("w:id"))] = el
        elif tag == qn("w:commentRangeEnd"):
            ends[el.get(qn("w:id"))] = el
        elif tag == qn("w:commentReference"):
            refs[el.get(qn("w:id"))] = el
    return starts, ends, refs


def collect_anchor_text(doc, cid, paras):
    """Reconstruct text between commentRangeStart and commentRangeEnd for comment `cid`."""
    body = doc.element.body
    nodes = list(body.iter())
    try:
        start_i = next(i for i, el in enumerate(nodes)
                       if el.tag == qn("w:commentRangeStart") and el.get(qn("w:id")) == cid)
        end_i = next(i for i, el in enumerate(nodes)
                     if el.tag == qn("w:commentRangeEnd") and el.get(qn("w:id")) == cid)
    except StopIteration:
        return "", None, None

    if end_i < start_i:
        start_i, end_i = end_i, start_i

    texts = []
    touched_paras = []
    for el in nodes[start_i + 1:end_i]:
        if el.tag == qn("w:t") and el.text:
            texts.append(el.text)
    # which paragraphs contain the range
    for p in paras:
        p_nodes = list(p["element"].iter())
        ids = {el.get(qn("w:id")) for el in p_nodes
               if el.tag in (qn("w:commentRangeStart"), qn("w:commentRangeEnd"))}
        if cid in ids:
            touched_paras.append(p)
    anchor = re.sub(r"\s+", " ", "".join(texts)).strip()
    return anchor, touched_paras[0] if touched_paras else None, touched_paras


def heading_context(paras, para_index):
    for i in range(para_index, -1, -1):
        if paras[i]["is_heading"] and paras[i]["text"]:
            return paras[i]["text"]
    return ""


# --------------------------------------------------------------------------- #
# style aggregation
# --------------------------------------------------------------------------- #

def sentences(text):
    return [s for s in re.split(r"(?<=[.!?。！？])\s+", text.strip()) if s.strip()]


def openings(text, n=2):
    words = re.findall(r"[\u3400-\u9fff]{1,4}|[A-Za-z][A-Za-z\-']+", text)
    return " ".join(words[:n]).lower()


def classify_intent(text):
    """Coarse rhetorical intent of a comment, used to describe style distribution."""
    t = text.lower()
    if QUESTION_MARK.search(text) and len(text) < 160:
        return "question"
    if re.search(r"^(why|how|what|为什么|为何|如何|怎么|是否|有没有|能否)", t):
        return "question"
    if re.search(r"(weak|flaw|problem|issue|unclear|missing|lack|concern|limitation|"
                 r"问题|不足|缺陷|没有|缺少|不清楚|存疑|局限|质疑|夸大|不严谨)", t):
        return "critique"
    if re.search(r"(novel|strength|good|great|clear|solid|elegant|interesting|"
                 r"亮点|创新|优点|很好|清晰|扎实|巧妙|借鉴|学习)", t):
        return "praise"
    if re.search(r"(could|should|suggest|consider|improve|extend|future|"
                 r"建议|可以|应该|改进|补充|延伸|未来|值得)", t):
        return "suggestion"
    if re.search(r"(i\.e\.|e\.g\.|means|that is|即|也就是说|指的是|解释|对应)", t):
        return "explanation"
    return "other"


def lexicon(texts, top=60):
    cjk = Counter()
    en = Counter()
    for t in texts:
        for m in re.findall(r"[\u3400-\u9fff]{2,4}", t):
            cjk[m] += 1
        for w in re.findall(r"[A-Za-z][A-Za-z\-']{2,}", t):
            lw = w.lower()
            if lw not in EN_STOP:
                en[lw] += 1
    return {"cjk": cjk.most_common(top), "en": en.most_common(top)}


def aggregate(records, per_doc):
    texts = [r["comment"] for r in records if r["comment"]]
    lens = [len(t) for t in texts]
    words = [len(re.findall(r"\S+", t)) for t in texts]
    sent = [len(sentences(t)) for t in texts]
    cjk_ratio = [len(CJK.findall(t)) / max(len(re.sub(r"\s", "", t)), 1) for t in texts]

    section_counter = Counter()
    for r in records:
        s = (r.get("section") or "").strip()
        if s:
            section_counter[re.sub(r"^[\d\.IVX]+\s*", "", s)[:40].lower()] += 1

    return {
        "n_comments": len(texts),
        "n_docs": len(per_doc),
        "comments_per_doc": per_doc,
        "length_chars": {
            "mean": round(sum(lens) / max(len(lens), 1), 1),
            "median": sorted(lens)[len(lens) // 2] if lens else 0,
            "min": min(lens) if lens else 0,
            "max": max(lens) if lens else 0,
        },
        "length_words_mean": round(sum(words) / max(len(words), 1), 1),
        "sentences_mean": round(sum(sent) / max(len(sent), 1), 2),
        "cjk_char_ratio_mean": round(sum(cjk_ratio) / max(len(cjk_ratio), 1), 3),
        "language": "zh" if sum(cjk_ratio) / max(len(cjk_ratio), 1) > 0.2 else "en",
        "intent_distribution": dict(Counter(classify_intent(t) for t in texts).most_common()),
        "opening_patterns": dict(Counter(openings(t) for t in texts).most_common(30)),
        "section_distribution": dict(section_counter.most_common(30)),
        "anchor_stats": {
            "anchored": sum(1 for r in records if r.get("anchor")),
            "anchor_len_mean": round(
                sum(len(r["anchor"]) for r in records if r.get("anchor"))
                / max(sum(1 for r in records if r.get("anchor")), 1), 1),
            "anchor_is_whole_para": sum(
                1 for r in records
                if r.get("anchor") and r.get("paragraph")
                and r["anchor"].strip() == r["paragraph"].strip()),
        },
        "authors": dict(Counter(r.get("author", "") for r in records).most_common()),
        "initials": dict(Counter(r.get("initials", "") for r in records).most_common()),
        "multiline_comments": sum(1 for t in texts if "\n" in t),
        "lexicon": lexicon(texts),
        "terminator_distribution": dict(
            Counter(t.strip()[-1:] for t in texts if t.strip()).most_common(12)),
    }


# --------------------------------------------------------------------------- #
# driver
# --------------------------------------------------------------------------- #

def analyze(path):
    doc = Document(path)
    paras = build_doc_model(doc)
    starts, ends, refs = anchors_by_comment_id(doc)

    comments = list(doc.comments)
    total_paras = max(len(paras), 1)
    records = []
    for c in comments:
        cid = str(c.comment_id)
        anchor, para, touched = collect_anchor_text(doc, cid, paras)
        p_idx = para["index"] if para is not None else None
        records.append({
            "doc": os.path.basename(path),
            "id": cid,
            "comment": c.text or "",
            "author": c.author or "",
            "initials": c.initials or "",
            "timestamp": str(c.timestamp) if c.timestamp else "",
            "anchor": anchor,
            "anchor_is_whole_para": bool(
                anchor and para and anchor.strip() == para["text"].strip()),
            "paragraph": para["text"] if para is not None else "",
            "paragraph_index": p_idx,
            "relative_position": round(p_idx / total_paras, 3) if p_idx is not None else None,
            "section": heading_context(paras, p_idx) if p_idx is not None else "",
            "n_paragraphs_touched": len(touched or []),
        })
    return records, len(comments)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Analyze annotated docx samples.")
    ap.add_argument("docx", nargs="+")
    ap.add_argument("--out-dir", default="samples_analysis")
    args = ap.parse_args(argv)

    out_dir = os.path.abspath(args.out_dir)
    os.makedirs(out_dir, exist_ok=True)

    all_records, per_doc = [], {}
    for path in args.docx:
        if not os.path.exists(path):
            print(f"[warn] missing: {path}", file=sys.stderr)
            continue
        recs, n = analyze(path)
        per_doc[os.path.basename(path)] = n
        all_records.extend(recs)
        stem = os.path.splitext(os.path.basename(path))[0]
        with open(os.path.join(out_dir, f"{stem}.comments.json"), "w", encoding="utf-8") as f:
            json.dump(recs, f, ensure_ascii=False, indent=2)

    style = aggregate(all_records, per_doc)
    with open(os.path.join(out_dir, "style.json"), "w", encoding="utf-8") as f:
        json.dump(style, f, ensure_ascii=False, indent=2)

    print(json.dumps({
        "out_dir": out_dir,
        "docs": len(per_doc),
        "comments": len(all_records),
        "language": style["language"],
        "length_chars": style["length_chars"],
        "intent_distribution": style["intent_distribution"],
        "anchor_stats": style["anchor_stats"],
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
