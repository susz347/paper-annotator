#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Extract a PDF paper into an ordered, ID-addressable block structure.

Output
------
<stem>.structure.json  machine-readable blocks (paragraphs / headings / figures / tables)
<stem>.blocks.md       human/LLM-readable outline with [Pxxx] IDs, used to author annotations

Block schema
------------
{
  "id":      "P012",           # stable ID, used as annotation target
  "kind":    "heading" | "para" | "figure" | "table" | "caption" | "meta",
  "level":   1..4,             # heading depth only
  "page":    3,
  "text":    "...",            # normalized plain text
  "section": "2 Method > 2.1 Setup",
  "column":  0 | 1,
  "bbox":    [x0, y0, x1, y1],
  "image":   "assets/P012.png" # figures/tables only
}

Usage
-----
python extract_pdf.py paper.pdf --out-dir out [--no-figures] [--zoom 2.0]
"""

from __future__ import annotations

import argparse
import json
import os
import re
import statistics
import sys
from collections import Counter, defaultdict

try:
    import pymupdf
except ImportError:  # pragma: no cover
    import fitz as pymupdf  # type: ignore


# --------------------------------------------------------------------------- #
# tuning constants
# --------------------------------------------------------------------------- #

HEADER_BAND = 0.065      # top fraction of page treated as running header
FOOTER_BAND = 0.935      # bottom fraction treated as running footer
GUTTER_MIN = 12.0        # min vertical gap (pt) that separates two text columns
MERGE_GAP_RATIO = 1.35   # max vertical gap (x line-height) to merge paragraphs
HEADING_MIN_CHARS = 2
HEADING_MAX_CHARS = 160
FIGURE_MIN_AREA = 0.018  # fraction of page area
TABLE_MIN_FILL = 0.5     # fraction of non-empty cells required for a real table

NUMBERED_HEADING = re.compile(
    r"^(?:"
    r"(?:\d{1,2})(?:\.\d{1,2}){0,3}"          # 1 / 2.1 / 3.2.1
    r"|[IVX]{1,5}"                            # I. II. III.
    r"|[A-H]"                                 # A. B. (appendix)
    r")[\.\s]\s*\S"
)
NAMED_HEADING = re.compile(
    r"^(abstract|introduction|background|related work|preliminaries|method(?:s|ology)?|"
    r"approach|architecture|model|experiments?|evaluation|results|discussion|analysis|"
    r"ablations?|limitations?|conclusion|conclusions|future work|acknowledg(?:e)?ments?|"
    r"references|bibliography|appendix|supplementary|reproducibility statement|"
    r"ethics statement|broader impact)\b",
    re.IGNORECASE,
)
CAPTION_RE = re.compile(r"^(fig(?:ure)?\.?|tab(?:le)?\.?|algorithm|alg\.?)\s*\d+", re.IGNORECASE)
PAGE_NUM_RE = re.compile(r"^[\s\-–—]*\d{1,4}[\s\-–—]*$")
SENTENCE_END = ".?!:;。？！；：)"
CJK_RE = re.compile(r"[\u3400-\u9fff\u3040-\u30ff\uac00-\ud7af]")


# --------------------------------------------------------------------------- #
# small helpers
# --------------------------------------------------------------------------- #

def clean_text(s: str) -> str:
    """Normalize whitespace, repair end-of-line hyphenation, drop soft hyphens."""
    s = s.replace("\u00ad", "").replace("\u2011", "-")
    s = re.sub(r"[ \t\u00a0]+", " ", s)
    s = re.sub(r"\s*\n\s*", " ", s)
    # re-join words broken by a hyphen at a line break: "inter- national" -> "international"
    s = re.sub(r"([A-Za-z])-\s+([a-z])", r"\1\2", s)
    return s.strip()


def is_cjk(s: str) -> bool:
    return bool(CJK_RE.search(s))


def union(a, b):
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3]))


def area(r) -> float:
    return max(0.0, r[2] - r[0]) * max(0.0, r[3] - r[1])


def overlap_ratio(inner, outer) -> float:
    """fraction of `inner` area that lies inside `outer`"""
    x0 = max(inner[0], outer[0])
    y0 = max(inner[1], outer[1])
    x1 = min(inner[2], outer[2])
    y1 = min(inner[3], outer[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0) / max(area(inner), 1e-6)


def clusters(rects, pad=4.0):
    """union-find clustering of nearby rects -> list of merged rects"""
    rects = [tuple(r) for r in rects]
    parent = list(range(len(rects)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i in range(len(rects)):
        for j in range(i + 1, len(rects)):
            a, b = rects[i], rects[j]
            if (a[0] - pad <= b[2] and b[0] - pad <= a[2]
                    and a[1] - pad <= b[3] and b[1] - pad <= a[3]):
                ri, rj = find(i), find(j)
                if ri != rj:
                    parent[ri] = rj

    merged = {}
    for i, r in enumerate(rects):
        root = find(i)
        merged[root] = union(merged[root], r) if root in merged else r
    return list(merged.values())


# --------------------------------------------------------------------------- #
# page-level extraction
# --------------------------------------------------------------------------- #

def page_text_blocks(page):
    """Return raw text blocks with per-block font statistics."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") != 0:
            continue
        lines = []
        for ln in b.get("lines", []):
            spans = [sp for sp in ln.get("spans", []) if sp.get("text", "").strip()]
            if not spans:
                continue
            text = "".join(sp["text"] for sp in spans)
            size = max(sp["size"] for sp in spans)
            fonts = [sp.get("font", "") for sp in spans]
            bold = any(("bold" in f.lower()) or ("black" in f.lower())
                       or ("demi" in f.lower()) or ("semibold" in f.lower()) for f in fonts)
            lines.append({"text": text, "size": size, "bold": bold, "bbox": ln["bbox"]})
        if not lines:
            continue
        text = clean_text("\n".join(l["text"] for l in lines))
        if not text:
            continue
        sizes = [l["size"] for l in lines]
        out.append({
            "kind": "text",
            "bbox": tuple(b["bbox"]),
            "text": text,
            "size": statistics.median(sizes),
            "max_size": max(sizes),
            "bold": sum(1 for l in lines if l["bold"]) >= len(lines) / 2,
            "n_lines": len(lines),
            "line_h": statistics.median([l["bbox"][3] - l["bbox"][1] for l in lines]),
        })
    return out


def page_image_blocks(page):
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b.get("type") == 1:
            out.append({"kind": "image", "bbox": tuple(b["bbox"])})
    return out


def detect_columns(blocks, page_width):
    """Return the blocks of one page in reading order, setting b["column"].

    Two-column detection looks for a vertical corridor that is free of text over a
    large fraction of the page's text height. Full-width blocks (title, abstract,
    wide figures) legitimately cross the corridor, so they are treated as band
    separators and their bands are read left-column-first.
    """
    if not blocks:
        return []

    def by_y(b):
        return sorted(blocks, key=lambda b: (round(b["bbox"][1], 1), b["bbox"][0]))

    total_h = sum(b["bbox"][3] - b["bbox"][1] for b in blocks)
    if total_h <= 0:
        return by_y(blocks)

    lo, hi = page_width * 0.22, page_width * 0.78
    step = 1.0
    x = lo
    covered = []          # (x, covered_height)
    while x <= hi:
        cov = 0.0
        for b in blocks:
            x0, y0, x1, y1 = b["bbox"]
            if x0 < x < x1:
                cov += (y1 - y0)
        covered.append((x, cov))
        x += step

    if not covered:
        return by_y(blocks)

    thresh = total_h * 0.22
    free = [x for x, c in covered if c <= thresh]
    if not free:
        return by_y(blocks)

    # widest contiguous free corridor
    best_run, cur_run = [], []
    prev = None
    for x in free:
        if prev is not None and x - prev > step * 1.5:
            if len(cur_run) > len(best_run):
                best_run = cur_run
            cur_run = []
        cur_run.append(x)
        prev = x
    if len(cur_run) > len(best_run):
        best_run = cur_run
    if len(best_run) * step < GUTTER_MIN:
        return by_y(blocks)

    best_x = (best_run[0] + best_run[-1]) / 2

    left, right, span = [], [], []
    for b in blocks:
        x0, _, x1, _ = b["bbox"]
        if x0 < best_x < x1:
            span.append(b)
        elif x1 <= best_x:
            left.append(b)
        else:
            right.append(b)

    left_chars = sum(len(b["text"]) for b in left)
    right_chars = sum(len(b["text"]) for b in right)
    if not left or not right or min(left_chars, right_chars) < 0.12 * (left_chars + right_chars):
        return by_y(blocks)

    left.sort(key=lambda b: b["bbox"][1])
    right.sort(key=lambda b: b["bbox"][1])
    span.sort(key=lambda b: b["bbox"][1])

    # full-width blocks split the page into bands; inside a band read left then right
    ordered = []
    cur_bottom = -1e9
    for sp in span:
        band_left = [b for b in left if cur_bottom <= b["bbox"][1] < sp["bbox"][1]]
        band_right = [b for b in right if cur_bottom <= b["bbox"][1] < sp["bbox"][1]]
        ordered.extend(band_left + band_right)
        ordered.append(sp)
        cur_bottom = sp["bbox"][3]
        left = [b for b in left if b["bbox"][1] >= cur_bottom]
        right = [b for b in right if b["bbox"][1] >= cur_bottom]
    ordered.extend(left + right)

    for b in ordered:
        b["column"] = 0 if b["bbox"][2] <= best_x else (1 if b["bbox"][0] >= best_x else -1)
    return ordered


def find_running_bands(pages_blocks, n_pages):
    """Detect header/footer text repeated across pages -> set of normalized strings."""
    counter = Counter()
    for blocks in pages_blocks:
        seen = set()
        for b in blocks:
            t = b["text"].strip()
            if len(t) <= 120:
                seen.add(re.sub(r"\d+", "#", t.lower()))
        counter.update(seen)
    threshold = max(3, int(n_pages * 0.4))
    return {t for t, c in counter.items() if c >= threshold}


def extract_tables(page):
    """Return [(bbox, rows)] for tables that look like real tables."""
    res = []
    try:
        finder = page.find_tables()
    except Exception:
        return res
    for tb in getattr(finder, "tables", []) or []:
        try:
            rows = tb.extract()
        except Exception:
            continue
        if not rows or len(rows) < 2:
            continue
        ncol = max(len(r) for r in rows)
        if ncol < 2:
            continue
        total = sum(len(r) for r in rows)
        filled = sum(1 for r in rows for c in r if c and str(c).strip())
        if total == 0 or filled / total < TABLE_MIN_FILL:
            continue
        bbox = tuple(tb.bbox)
        if (bbox[2] - bbox[0]) < page.rect.width * 0.2:
            continue
        res.append((bbox, [[clean_text(str(c or "")) for c in r] for r in rows]))
    return res


def find_vector_figures(page, text_rects, excluded):
    """Cluster vector drawings into figure regions."""
    rects = []
    for d in page.get_drawings():
        r = d.get("rect")
        if r is None:
            continue
        r = (r.x0, r.y0, r.x1, r.y1)
        w, h = r[2] - r[0], r[3] - r[1]
        if w < 2.0 or h < 2.0:      # rules, table borders, hairlines
            continue
        rects.append(r)
    if not rects:
        return []
    page_area = page.rect.width * page.rect.height
    out = []
    for c in clusters(rects, pad=5.0):
        if area(c) < page_area * FIGURE_MIN_AREA:
            continue
        if any(overlap_ratio(c, e) > 0.5 for e in excluded):
            continue
        text_cov = sum(overlap_ratio(c, t) for t in text_rects)
        if text_cov > 0.55:          # mostly text -> not a figure
            continue
        out.append(c)
    return out


def render_clip(page, bbox, path, zoom=2.0):
    clip = pymupdf.Rect(*bbox)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    pix.save(path)
    return path


# --------------------------------------------------------------------------- #
# main pipeline
# --------------------------------------------------------------------------- #

def extract(pdf_path, out_dir, with_figures=True, zoom=2.0):
    os.makedirs(out_dir, exist_ok=True)
    asset_dir = os.path.join(out_dir, "assets")
    if with_figures:
        os.makedirs(asset_dir, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    n_pages = doc.page_count

    raw_pages = []
    for page in doc:
        raw_pages.append({
            "page": page,
            "text": page_text_blocks(page),
            "images": page_image_blocks(page),
            "width": page.rect.width,
            "height": page.rect.height,
        })

    # ---- body font size = char-weighted median over the whole document ----
    size_weights = Counter()
    for p in raw_pages:
        for b in p["text"]:
            size_weights[round(b["size"], 1)] += len(b["text"])
    body_size = size_weights.most_common(1)[0][0] if size_weights else 10.0

    running = find_running_bands([p["text"] for p in raw_pages], n_pages)

    blocks = []
    for pno, p in enumerate(raw_pages, start=1):
        page = p["page"]
        H, W = p["height"], p["width"]

        keep = []
        for b in p["text"]:
            x0, y0, x1, y1 = b["bbox"]
            t = b["text"].strip()
            if not t:
                continue
            if y1 < H * HEADER_BAND or y0 > H * FOOTER_BAND:
                if PAGE_NUM_RE.match(t) or re.sub(r"\d+", "#", t.lower()) in running:
                    continue
            if PAGE_NUM_RE.match(t) and len(t) <= 4:
                continue
            if re.sub(r"\d+", "#", t.lower()) in running:
                continue
            keep.append(b)

        tables = extract_tables(page) if with_figures else []
        table_rects = [t[0] for t in tables]

        # text blocks swallowed by a detected table are dropped (table carries the content)
        keep = [b for b in keep if not any(overlap_ratio(b["bbox"], r) > 0.6 for r in table_rects)]

        ordered = detect_columns(keep, W)

        # merge paragraph fragments that were split into separate blocks
        merged = []
        for b in ordered:
            if merged:
                prev = merged[-1]
                gap = b["bbox"][1] - prev["bbox"][3]
                same_col = prev.get("column", 0) == b.get("column", 0)
                cont = (prev["text"][-1:] not in SENTENCE_END
                        and (b["text"][:1].islower() or b["text"][:1] in "([,\""))
                if (same_col and cont and 0 <= gap <= prev["line_h"] * MERGE_GAP_RATIO
                        and abs(prev["size"] - b["size"]) < 0.8
                        and len(prev["text"]) > 40):
                    prev["text"] = clean_text(prev["text"] + " " + b["text"])
                    prev["bbox"] = union(prev["bbox"], b["bbox"])
                    prev["n_lines"] += b["n_lines"]
                    continue
            merged.append(b)

        for b in merged:
            blocks.append({
                "kind": "text", "page": pno, "bbox": tuple(b["bbox"]),
                "text": b["text"], "size": b["size"], "max_size": b["max_size"],
                "bold": b["bold"], "column": b.get("column", 0),
            })

        if with_figures:
            text_rects = [b["bbox"] for b in merged]
            fig_rects = [i["bbox"] for i in p["images"]]
            fig_rects += find_vector_figures(page, text_rects, table_rects + fig_rects)
            for r in clusters(fig_rects, pad=2.0):
                if area(r) < W * H * FIGURE_MIN_AREA:
                    continue
                blocks.append({"kind": "figure", "page": pno, "bbox": tuple(r), "text": ""})
            for bbox, rows in tables:
                blocks.append({"kind": "table", "page": pno, "bbox": tuple(bbox),
                               "text": "", "rows": rows})

    # ---- reading order across the page: keep per-page order, sort figures in place ----
    blocks.sort(key=lambda b: (b["page"], 0))
    # stable within-page order already established; rebuild with y for figures/tables
    final = []
    by_page = defaultdict(list)
    for b in blocks:
        by_page[b["page"]].append(b)
    for pno in sorted(by_page):
        page_items = by_page[pno]
        texts = [b for b in page_items if b["kind"] == "text"]
        others = [b for b in page_items if b["kind"] != "text"]
        seq = list(texts)
        for o in others:
            idx = len(seq)
            for i, t in enumerate(seq):
                if t["bbox"][1] > o["bbox"][1]:
                    idx = i
                    break
            seq.insert(idx, o)
        final.extend(seq)

    # ---- classify text blocks ----
    for b in final:
        if b["kind"] != "text":
            continue
        b["kind"] = classify(b, body_size)

    # ---- assign IDs, sections, render figures ----
    section_stack = []
    counter = 0
    for b in final:
        counter += 1
        b["id"] = f"P{counter:03d}"
        if b["kind"] == "heading":
            lvl = b.get("level", 1)
            section_stack = section_stack[:lvl - 1]
            section_stack.append(b["text"])
            b["section"] = " > ".join(section_stack)
        else:
            b["section"] = " > ".join(section_stack)
        if b["kind"] in ("figure", "table") and with_figures:
            try:
                path = os.path.join(asset_dir, f"{b['id']}.png")
                render_clip(doc[b["page"] - 1], b["bbox"], path, zoom)
                b["image"] = os.path.relpath(path, out_dir).replace("\\", "/")
            except Exception as exc:  # pragma: no cover
                b["image"] = None
                b["render_error"] = str(exc)

    doc.close()

    structure = {
        "source": os.path.abspath(pdf_path),
        "pages": n_pages,
        "body_font_size": body_size,
        "blocks": [
            {k: (list(v) if isinstance(v, tuple) else v) for k, v in b.items()
             if k not in ("rows",) or b["kind"] == "table"}
            for b in final
        ],
    }
    return structure


def classify(b, body_size) -> str:
    t = b["text"].strip()
    if CAPTION_RE.match(t):
        return "caption"
    if len(t) < HEADING_MIN_CHARS:
        return "meta"
    big = b["max_size"] >= body_size * 1.06
    if len(t) <= HEADING_MAX_CHARS and not t.endswith((".", ",", ";")):
        if NUMBERED_HEADING.match(t) or NAMED_HEADING.match(t):
            if big or b["bold"] or len(t) <= 70:
                return "heading"
        if big and b["bold"] and len(t) <= 90 and "\n" not in t:
            return "heading"
    if len(t) < 60 and t.isupper() and big:
        return "heading"
    return "para"


def assign_levels(structure):
    """Depth for heading blocks, from numbering depth or font-size rank."""
    blocks = structure["blocks"]
    headings = [b for b in blocks if b["kind"] == "heading"]
    if not headings:
        return structure

    # the document title: largest heading on page 1, clearly bigger than the rest
    page1 = [b for b in headings if b["page"] == 1]
    if page1:
        top = max(page1, key=lambda b: b.get("max_size", 0))
        rest = [b for b in page1 if b is not top]
        body = structure.get("body_font_size", 10.0)
        if (top.get("max_size", 0) >= body * 1.25
                and (not rest or top.get("max_size", 0)
                     > max(r.get("max_size", 0) for r in rest) + 0.4)):
            top["kind"] = "title"
            top["level"] = 0
            headings = [b for b in headings if b["kind"] == "heading"]

    sizes = sorted({round(b.get("max_size", 0), 1) for b in headings}, reverse=True)
    for b in headings:
        m = re.match(r"^(\d{1,2}(?:\.\d{1,2}){0,3}|[IVX]{1,5}|[A-H])[\.\s]", b["text"])
        if m:
            tok = m.group(1)
            b["level"] = tok.count(".") + 1
        elif NAMED_HEADING.match(b["text"].strip()):
            b["level"] = 1          # canonical top-level section names
        else:
            b["level"] = sizes.index(round(b.get("max_size", 0), 1)) + 1
            b["level"] = min(b["level"], 3)

    # rebuild section paths now that levels are final
    stack = []
    for b in blocks:
        if b["kind"] == "heading":
            lvl = b.get("level", 1)
            stack = stack[:lvl - 1]
            stack.append(b["text"])
            b["section"] = " > ".join(stack)
        elif b["kind"] == "title":
            b["section"] = b["text"]
        else:
            b["section"] = " > ".join(stack)
    return structure


def write_blocks_md(structure, path):
    lines = [
        f"# Block outline — {os.path.basename(structure['source'])}",
        "",
        f"pages: {structure['pages']}  |  blocks: {len(structure['blocks'])}  "
        f"|  body font: {structure['body_font_size']}",
        "",
        "For page annotations use the PDF page numbers. Verify tables directly in the PDF.",

        "",
    ]
    for b in structure["blocks"]:
        tag = b["id"]
        if b["kind"] == "title":
            lines.append(f"\n# [{tag}] {b['text']}")
            lines.append(f"*page {b['page']} — document title*")
        elif b["kind"] == "heading":
            lines.append(f"\n## [{tag}] {'#' * b.get('level', 1)} {b['text']}")
            lines.append(f"*page {b['page']}*")
        elif b["kind"] == "figure":
            lines.append(f"\n[{tag}] (figure, page {b['page']}) {b.get('image', '')}")
        elif b["kind"] == "table":
            rows = b.get("rows") or []
            lines.append(f"\n[{tag}] (table, page {b['page']}) {len(rows)}x"
                         f"{max((len(r) for r in rows), default=0)}")
            for r in rows[:4]:
                lines.append("    | " + " | ".join(r) + " |")
            if len(rows) > 4:
                lines.append(f"    ... ({len(rows) - 4} more rows)")
        else:
            lines.append(f"\n[{tag}] ({b['kind']}, page {b['page']}) {b['text']}")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Extract PDF paper into addressable blocks.")
    ap.add_argument("pdf")
    ap.add_argument("--out-dir", default=None, help="default: <pdf dir>/<pdf stem>_extract")
    ap.add_argument("--no-figures", action="store_true")
    ap.add_argument("--zoom", type=float, default=2.0)
    args = ap.parse_args(argv)

    pdf = os.path.abspath(args.pdf)
    if not os.path.exists(pdf):
        sys.exit(f"PDF not found: {pdf}")
    stem = os.path.splitext(os.path.basename(pdf))[0]
    out_dir = os.path.abspath(args.out_dir or os.path.join(os.path.dirname(pdf), f"{stem}_extract"))

    structure = extract(pdf, out_dir, with_figures=not args.no_figures, zoom=args.zoom)
    structure = assign_levels(structure)

    sj = os.path.join(out_dir, f"{stem}.structure.json")
    with open(sj, "w", encoding="utf-8") as f:
        json.dump(structure, f, ensure_ascii=False, indent=2)
    md = os.path.join(out_dir, f"{stem}.blocks.md")
    write_blocks_md(structure, md)

    kinds = Counter(b["kind"] for b in structure["blocks"])
    print(json.dumps({
        "structure_json": sj,
        "blocks_md": md,
        "pages": structure["pages"],
        "blocks": len(structure["blocks"]),
        "kinds": dict(kinds),
        "body_font_size": structure["body_font_size"],
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
