#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build v3 report plans or legacy v2 annotations. See references/plan.md."""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

import pymupdf
import report_tools as rt
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---- layout constants measured from the samples (NoT_CVPR2025_逐页批注.docx) ----
ACCENT = RGBColor(0xC7, 0x19, 0x19)      # ｜ headings and page label
BODY = RGBColor(0x1F, 0x29, 0x33)        # body text
MUTED = RGBColor(0x9A, 0xA0, 0xA6)       # page label suffix
SHADE = "F7F6F1"                         # optional right-cell shading

# Portrait (1 page per row) widths, measured from NoT_CVPR2025_逐页批注.docx
LEFT_W = Cm(11.8)
RIGHT_W = Cm(7.7)
MARGIN_LR = Cm(0.75)
MARGIN_T = Cm(1.15)
MARGIN_B = Cm(1.0)

# Landscape geometry (used when several pages share a row)
A4_W, A4_H = Cm(21.0), Cm(29.7)
CELL_PAD = Cm(0.2)                        # per-cell horizontal padding allowance
MIN_ANNOT_W = Cm(6.0)                     # never squeeze commentary below this

LATIN = "Times New Roman"
CJK = "宋体"

SZ_PAGE_NUM = 11.0
SZ_PAGE_LABEL = 7.5
SZ_HEAD = 9.0
SZ_BODY = 8.5
SZ_TITLE = 16.0
SZ_META = 9.0
SZ_SUMMARY_HEAD = 11.0
SZ_PUB = 9.5

# ---- mandatory publication metadata -------------------------------------- #
# Every annotation must state where the paper came from. Keys are fixed so the
# renderer can verify them; a missing field is an error, never a silent gap.
PUB_LABELS = (
    ("date", "发布日期"),
    ("venue", "发布平台 / 来源"),
    ("type", "期刊类型"),
)
UNCONFIRMED_TOKENS = ("未提供", "待确认")   # allowed placeholder wording


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #

def set_fonts(run, latin=LATIN, cjk=CJK):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rf)
    rf.set(qn("w:ascii"), latin)
    rf.set(qn("w:hAnsi"), latin)
    rf.set(qn("w:eastAsia"), cjk)


def add_run(p, text, *, size=SZ_BODY, bold=False, color=BODY, italic=False):
    r = p.add_run(text)
    set_fonts(r)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if color is not None:
        r.font.color.rgb = color
    return r


# inline markup understood in body text:
#   **bold**      -> bold, body colour
#   !!accent!!    -> bold, accent (red) colour
RICH_RE = re.compile(r"(\*\*.+?\*\*|!!.+?!!)", re.DOTALL)


def add_rich(p, text, *, size=SZ_BODY, color=BODY):
    """Add `text` to paragraph `p`, honouring **bold** and !!accent!! markup."""
    for part in RICH_RE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            add_run(p, part[2:-2], size=size, bold=True, color=color)
        elif part.startswith("!!") and part.endswith("!!") and len(part) > 4:
            add_run(p, part[2:-2], size=size, bold=True, color=ACCENT)
        else:
            add_run(p, part, size=size, color=color)


def add_value_runs(p, val, *, size=SZ_PUB):
    """Render a publication value, highlighting only the 未提供/待确认 fragments.

    The confirmed part stays in body colour so the reader can tell at a glance
    which part of a field is actually evidenced by the paper.
    """
    parts = re.split("(" + "|".join(UNCONFIRMED_TOKENS) + ")", val)
    for part in parts:
        if not part:
            continue
        unconfirmed = part in UNCONFIRMED_TOKENS
        add_rich(p, part, size=size, color=ACCENT if unconfirmed else BODY)


def as_lines(body):
    if body is None:
        return []
    if isinstance(body, str):
        return [x for x in body.split("\n")]
    return list(body)


def check_publication(plan):
    """Validate the mandatory publication block.

    Returns a dict with the resolved fields plus `missing_fields` (hard error)
    and `unconfirmed_fields` (allowed, but flagged so the reader sees it).
    """
    pub = plan.get("publication")
    if not isinstance(pub, dict):
        return {"present": False, "fields": {}, "missing_fields": [l for _, l in PUB_LABELS],
                "unconfirmed_fields": [], "ok": False}

    fields, missing, unconfirmed = {}, [], []
    for key, label in PUB_LABELS:
        val = (pub.get(key) or "").strip()
        if not val:
            missing.append(label)
            fields[label] = None
            continue
        fields[label] = val
        if any(tok in val for tok in UNCONFIRMED_TOKENS):
            unconfirmed.append(label)
    return {"present": True, "fields": fields, "missing_fields": missing,
            "unconfirmed_fields": unconfirmed, "ok": not missing}


def shade_cell(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.makeelement(qn("w:shd"), {})
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def no_borders(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.makeelement(qn("w:tblBorders"), {})
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = borders.makeelement(qn(f"w:{edge}"), {})
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        borders.append(el)
    tblPr.append(borders)


def render_page(doc, page_no, path, zoom, crop=False):
    page = doc[page_no - 1]
    clip = content_bbox(page) if crop else None
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    pix.save(path)
    return path


PAGE_NUM_ONLY = re.compile(r"^[\dIVXivx]{1,4}$")


def content_bbox(page, pad=7.0):
    """Bounding box of the page's substantive content (text, images, vector art).

    Running heads / bare page numbers in the outer margins are ignored so the
    white margin can be trimmed away; every other element is included, which
    guarantees no body text or figure is cut.
    """
    H, W = page.rect.height, page.rect.width
    page_area = H * W
    boxes = []

    for b in page.get_text("dict")["blocks"]:
        bbox = b["bbox"]
        if b.get("type") == 1:
            boxes.append(tuple(bbox))
            continue
        text = "".join(s.get("text", "") for l in b.get("lines", []) for s in l.get("spans", []))
        text = text.strip()
        if not text:
            continue
        # bare page number in the top/bottom band is not content
        if PAGE_NUM_ONLY.match(text) and (bbox[1] < H * 0.08 or bbox[3] > H * 0.92):
            continue
        boxes.append(tuple(bbox))

    for d in page.get_drawings():
        r = d.get("rect")
        if r is None:
            continue
        if (r.width * r.height) > page_area * 0.8:     # page-sized background
            continue
        boxes.append((r.x0, r.y0, r.x1, r.y1))

    if not boxes:
        return page.rect

    x0 = min(b[0] for b in boxes); y0 = min(b[1] for b in boxes)
    x1 = max(b[2] for b in boxes); y1 = max(b[3] for b in boxes)
    return pymupdf.Rect(
        max(page.rect.x0, x0 - pad),
        max(page.rect.y0, y0 - pad),
        min(page.rect.x1, x1 + pad),
        min(page.rect.y1, y1 + pad),
    )


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = tcPr.makeelement(qn("w:tcMar"), {})
    for tag, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = mar.makeelement(qn(f"w:{tag}"), {})
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


# --------------------------------------------------------------------------- #
# cell writers
# --------------------------------------------------------------------------- #

def write_page_cell(cell, page_no, label, sections, first=True, clear=True):
    if clear:
        cell.text = ""
    set_cell_margins(cell)

    p = cell.paragraphs[0] if (clear and first) else cell.add_paragraph()
    p.paragraph_format.space_before = Pt(0 if first else 9)
    p.paragraph_format.space_after = Pt(4)
    add_run(p, f"p.{page_no}", size=SZ_PAGE_NUM, bold=True, color=ACCENT)
    if label:
        add_run(p, "　" + label, size=SZ_PAGE_LABEL, color=MUTED)

    for sec in sections:
        head = (sec.get("head") or "").strip().lstrip("｜| ")
        lines = [x for x in as_lines(sec.get("body")) if x.strip()]
        if head:
            hp = cell.add_paragraph()
            hp.paragraph_format.space_before = Pt(5)
            hp.paragraph_format.space_after = Pt(1)
            add_run(hp, "｜" + head, size=SZ_HEAD, bold=True, color=ACCENT)
        for ln in lines:
            bp = cell.add_paragraph()
            bp.paragraph_format.space_before = Pt(0)
            bp.paragraph_format.space_after = Pt(2)
            bp.paragraph_format.line_spacing = 1.15
            add_rich(bp, ln)


def write_pages_cell(cell, entries):
    """Commentary cell holding the annotations of every page in the row.

    The cell is cleared once; each page block is appended, so no earlier page is lost.
    """
    for i, (page_no, label, sections) in enumerate(entries):
        write_page_cell(cell, page_no, label, sections, first=(i == 0),
                        clear=(i == 0))


def write_caption_cell(cell, text, image_path=None):
    cell.text = ""
    set_cell_margins(cell)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    if image_path and os.path.exists(image_path):
        p.add_run().add_picture(image_path, width=Cm(15))
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_rich(p2, text, color=BODY)
    else:
        add_rich(p, text, color=BODY)


def write_block(doc, head, body, *, head_style="plain", size=10.0,
                space_before=8, indent=True):
    """head_style: 'pipe' = red ｜heading, 'plain' = black bold heading,
    'inline' = black bold label followed by body on the same line."""
    lines = [x for x in as_lines(body) if x.strip()]

    if head and head_style == "inline":
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.25
        add_run(p, head + "　", size=size, bold=True, color=BODY)
        for i, ln in enumerate(lines):
            if i:
                add_run(p, "　　", size=size, color=BODY)
            add_rich(p, ln, size=size)
        return

    if head:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        if head_style == "pipe":
            add_run(p, "｜" + head, size=SZ_SUMMARY_HEAD, bold=True, color=ACCENT)
        else:
            add_run(p, head, size=size + 0.5, bold=True, color=BODY)

    for ln in lines:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.35
        if indent:
            p.paragraph_format.first_line_indent = Pt(size * 2)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_rich(p, ln, size=size)


# --------------------------------------------------------------------------- #
# main build
# --------------------------------------------------------------------------- #

def build(pdf_path, plan, out_path, zoom=2.0, shade=False, work_dir=None,
          pages_per_row=1, orientation=None, plan_path=None, crop=False):
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = LATIN
    style.font.size = Pt(SZ_BODY)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), CJK)

    n_per_row = max(1, int(pages_per_row))
    if orientation is None:
        orientation = "landscape" if n_per_row > 1 else "portrait"

    sec = doc.sections[0]
    if orientation == "landscape":
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = A4_H, A4_W
    else:
        sec.page_width, sec.page_height = A4_W, A4_H
    sec.left_margin = sec.right_margin = MARGIN_LR
    sec.top_margin = MARGIN_T
    sec.bottom_margin = MARGIN_B

    usable = sec.page_width - MARGIN_LR * 2
    if n_per_row == 1:
        page_w = usable * (0.62 if orientation == "portrait" else 0.60)
        annot_w = usable - page_w
    else:
        annot_w = max(MIN_ANNOT_W, usable * (0.36 if orientation == "portrait" else 0.33))
        page_w = (usable - annot_w) / n_per_row
        if page_w < Cm(6.0):
            page_w = Cm(6.0)
            annot_w = usable - page_w * n_per_row

    # normalize to integral EMU: float widths break tblGrid serialization.
    # Length arithmetic with floats yields plain EMU floats, so convert explicitly.
    EMU_PER_CM = 360000
    page_w = Cm(round(float(page_w) / EMU_PER_CM, 2))
    annot_w = Cm(round(float(annot_w) / EMU_PER_CM, 2))

    pdf = pymupdf.open(pdf_path)
    n_pages = pdf.page_count
    modern = plan.get("version", 2) == 3
    base = rt.Path(plan_path or ".").resolve()
    if plan_path:
        base = base.parent
    rt.require(check_publication(plan)["ok"], "文献信息须包含日期、来源和论文类型")
    notes = rt.validate(plan,pdf,base) if modern else []
    for c in plan.get("captions", []):
        if c.get("image"):
            c["image"] = str(base / c["image"])

    work_dir = work_dir or os.path.join(os.path.dirname(out_path), "page_images")
    os.makedirs(work_dir, exist_ok=True)

    report = {"rendered": [], "missing_page": [], "unannotated_pages": [],
              "empty_cells": [], "captions": 0}

    # ---- title / meta ----
    if plan.get("title"):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        add_run(p, plan["title"], size=SZ_TITLE, bold=True, color=BODY)
    if plan.get("meta"):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        add_run(p, plan["meta"], size=SZ_META, color=MUTED)

    # ---- mandatory publication metadata block ----
    pub_check = check_publication(plan)
    report["publication"] = pub_check
    if pub_check["present"]:
        hp = doc.add_paragraph()
        hp.paragraph_format.space_before = Pt(2)
        hp.paragraph_format.space_after = Pt(3)
        add_run(hp, "｜文献信息", size=SZ_SUMMARY_HEAD, bold=True, color=ACCENT)

        pub = plan["publication"]
        for key, label in PUB_LABELS:
            val = (pub.get(key) or "").strip()
            if not val:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.25
            add_run(p, label + "　", size=SZ_PUB, bold=True, color=BODY)
            add_value_runs(p, val, size=SZ_PUB)

        for extra in pub.get("extra", []) or []:
            label = (extra.get("label") or "").strip()
            val = (extra.get("value") or "").strip()
            if not val:
                continue
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.25
            if label:
                add_run(p, label + "　", size=SZ_PUB, bold=True, color=BODY)
            add_value_runs(p, val, size=SZ_PUB)

    if modern:
        rt.sources(doc, pub, add_run)
        report.update(mode=plan.get("mode","report"),omitted=plan.get("omitted",[]),review_notes=notes)
    for blk in plan.get("header_block", []):
        segs = blk.get("segments")
        if segs:
            # several labelled segments on one compact line
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            for i, s in enumerate(segs):
                if i:
                    add_run(p, "　　", size=9.5, color=BODY)
                add_run(p, (s.get("head") or "") + "　", size=9.5, bold=True, color=BODY)
                for j, ln in enumerate([x for x in as_lines(s.get("body")) if x.strip()]):
                    if j:
                        add_run(p, "　", size=9.5, color=BODY)
                    add_rich(p, ln, size=9.5)
            continue
        write_block(doc, blk.get("head"), blk.get("body"),
                    head_style="inline", size=9.5, space_before=4, indent=False)

    # ---- page table ----
    pages = plan.get("pages", [])
    captions = plan.get("captions", [])
    n_per_row = max(1, int(pages_per_row))

    valid = []
    for entry in pages:
        pno = entry.get("page")
        if not isinstance(pno, int) or not (1 <= pno <= n_pages):
            report["missing_page"].append(pno)
            continue
        valid.append(entry)

    if valid or captions:
        ncols = n_per_row + 1
        def new_table():
            table = doc.add_table(rows=0, cols=ncols)
            table.autofit = False
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            no_borders(table)

            # Set the grid up front: setting only tcW leaves tblGrid at default equal
            # widths, and Word then clips images that are wider than their grid cell.
            for i in range(n_per_row):
                table.columns[i].width = page_w
            table.columns[ncols - 1].width = annot_w

            return table

        table = new_table()
        cap_by_after = {}
        for c in captions:
            cap_by_after.setdefault(c.get("after_page"), []).append(c)

        def emit_caps(key):
            for c in cap_by_after.get(key, []):
                row = table.add_row()
                cell = row.cells[0].merge(row.cells[ncols - 1])
                write_caption_cell(cell, c.get("text", ""), c.get("image"))
                report["captions"] += 1

        def emit_chunk(chunk):
            row = table.add_row()
            if modern:
                row._tr.get_or_add_trPr().append(rt.E("w:cantSplit"))
            entries = []
            for i, entry in enumerate(chunk):
                pno = entry["page"]
                img = os.path.join(work_dir, f"p{pno:03d}.png")
                render_page(pdf, pno, img, zoom, crop=crop)
                report["rendered"].append(pno)

                c = row.cells[i]
                c.width = page_w
                set_cell_margins(c, top=40, bottom=40, left=40, right=40)
                lp = c.paragraphs[0]
                lp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                lp.paragraph_format.space_after = Pt(0)
                shape = lp.add_run().add_picture(img, width=page_w - CELL_PAD)
                limit=sec.page_height-sec.top_margin-sec.bottom_margin-Cm(1)
                if modern and pno==valid[0]["page"] and orientation=="portrait":
                    header_lines=sum(max(1,(len(par.text)+46)//47) for par in doc.paragraphs)
                    limit=min(limit,Cm(max(14.5,24.1-.63*header_lines)))
                if shape.height>limit:
                    shape.width=round(shape.width*limit/shape.height)
                    shape.height=int(limit)
                shape._inline.docPr.set("descr",f"原文 p.{pno}")

                sections = entry.get("sections") or []
                if not sections:
                    report["empty_cells"].append(pno)
                entries.append((pno, entry.get("label", ""), sections))

            ann = row.cells[ncols - 1]
            ann.width = annot_w
            write_pages_cell(ann, entries)
            if shade:
                shade_cell(ann, SHADE)

        emit_caps(None)
        for i in range(0, len(valid), n_per_row):
            chunk = valid[i:i + n_per_row]
            if modern and i:
                separator=doc.add_paragraph()
                separator.paragraph_format.page_break_before=True
                separator.paragraph_format.space_after=Pt(0)
                separator.paragraph_format.space_before=Pt(0)
                separator.paragraph_format.line_spacing=Pt(1)
                table = new_table()
            emit_chunk(chunk)
            for entry in chunk:
                emit_caps(entry["page"])

        for c in cap_by_after.get("end", []):
            row = table.add_row()
            cell = row.cells[0].merge(row.cells[ncols - 1])
            write_caption_cell(cell, c.get("text", ""), c.get("image"))
            report["captions"] += 1

    annotated = {e.get("page") for e in pages}
    report["unannotated_pages"] = [i for i in range(1, n_pages + 1) if i not in annotated]
    report["pdf_pages"] = n_pages
    report["annotated_pages"] = len([p for p in annotated if isinstance(p, int)])
    report["pages_per_row"] = n_per_row
    report["rows"] = (len(valid) + n_per_row - 1) // n_per_row if valid else 0

    if modern:
        report["unannotated_pages"] = sorted(set(report["unannotated_pages"]) -
            {n for group in plan.get("omitted",[]) for n in group["pages"]})
        rt.lesson(doc,plan,pdf,base,add_run,write_block)
        pdf.close()
        doc.save(out_path)
        return report
    pdf.close()

    # ---- summary ----
    summary = plan.get("summary")
    if summary:
        write_block(doc, summary.get("heading", "评价与可借鉴点"), None,
                    head_style="pipe", space_before=14)
        for blk in summary.get("blocks", []):
            write_block(doc, blk.get("head"), blk.get("body"),
                        head_style="plain", space_before=8)

    concl = plan.get("conclusion")
    if concl:
        write_block(doc, concl.get("head", "一句话结论"), concl.get("body"),
                    head_style="plain", space_before=12)

    # ---- postscript: an extra section appended after everything else ----
    post = plan.get("postscript")
    if post:
        write_block(doc, post.get("heading", "算法解析"), None,
                    head_style="pipe", space_before=16)

        img = post.get("image")
        if img:
            if not os.path.isabs(img):
                base = os.path.dirname(os.path.abspath(plan_path))
                img = os.path.join(base, img)
            if os.path.exists(img):
                tp = doc.add_paragraph()
                tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                tp.paragraph_format.space_before = Pt(4)
                tp.paragraph_format.space_after = Pt(6)
                tp.add_run().add_picture(img, width=Cm(post.get("image_width_cm", 17.0)))
                report["postscript_image"] = img
            else:
                report["postscript_image_missing"] = img

        if post.get("caption"):
            cp = doc.add_paragraph()
            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_after = Pt(8)
            add_run(cp, post["caption"], size=8.5, color=MUTED)

        if post.get("lead"):
            write_block(doc, None, post["lead"], head_style="plain",
                        space_before=4)

        for blk in post.get("blocks", []):
            write_block(doc, blk.get("head"), blk.get("body"),
                        head_style="plain", space_before=8)

    doc.save(out_path)
    return report


def verify(path, expected_rows, expected_images, pub_check=None):
    doc = Document(path)
    tables = doc.tables
    rows = sum(len(t.rows) for t in tables)
    drawings = sum(len(t._tbl.findall(".//" + qn("w:drawing"))) for t in tables)
    sec = doc.sections[0]

    # the publication block must actually be in the document text
    all_text = "\n".join(p.text for p in doc.paragraphs)
    pub_labels_present = {label: (label in all_text) for _, label in PUB_LABELS}
    pub_ok = all(pub_labels_present.values()) and bool(pub_check and pub_check.get("ok"))

    return {
        "file": path,
        "tables": len(tables),
        "rows": rows,
        "rows_expected": expected_rows,
        "images_in_tables": drawings,
        "images_expected": expected_images,
        "orientation": "landscape" if sec.page_width > sec.page_height else "portrait",
        "page_cm": [round(sec.page_width.cm, 1), round(sec.page_height.cm, 1)],
        "publication_block": {
            "labels_present": pub_labels_present,
            "ok": pub_ok,
        },
        "ok": rows == expected_rows and drawings == expected_images and pub_ok,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build page-by-page annotation docx.")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--zoom", type=float, default=2.0, help="page render scale")
    ap.add_argument("--shade", action="store_true", help="shade the commentary column")
    ap.add_argument("--work-dir", default=None)
    ap.add_argument("--report", default=None)
    ap.add_argument("--pages-per-row", type=int, default=1,
                    help="how many paper pages share one row (default 1)")
    ap.add_argument("--orientation", choices=["portrait", "landscape"], default=None,
                    help="default: landscape when --pages-per-row > 1")
    ap.add_argument("--crop", action="store_true",
                    help="trim the white margins around each page's content before embedding")
    args = ap.parse_args(argv)

    pdf = os.path.abspath(args.pdf)
    with open(args.plan, encoding="utf-8") as f:
        plan = json.load(f)
    out = os.path.abspath(args.out)
    if not out.lower().endswith(".docx") or plan.get("version") not in (None,2,3):
        sys.exit("请使用 .docx 和版本号 2 或 3")
    if "version" not in plan and ("lesson" in plan or "mode" in plan):
        sys.exit("新版计划须写 version 3")
    if args.report:
        rt.require(os.path.realpath(args.report) not in {os.path.realpath(x) for x in (pdf,args.plan,out)}, "报告路径与输入或输出冲突")
        os.makedirs(os.path.dirname(os.path.abspath(args.report)), exist_ok=True)
    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)

    try:
        report = build(pdf, plan, out, zoom=args.zoom, shade=args.shade,
                   work_dir=args.work_dir, pages_per_row=args.pages_per_row,
                   orientation=args.orientation, plan_path=os.path.abspath(args.plan),
                   crop=args.crop)
    except (ValueError, OSError, KeyError, TypeError, IndexError) as error:
        failed = {"verification":{"ok":False},"error":str(error)}
        if args.report:
            rt.Path(args.report).write_text(json.dumps(failed, ensure_ascii=False, indent=2), encoding="utf-8")
        sys.exit("计划或素材校验未通过 — " + str(error))
    expected_rows = report["rows"] + report["captions"]
    report["verification"] = verify(out, expected_rows, report["annotated_pages"] + sum(bool(c.get("image")) for c in plan.get("captions", [])),
                                    report.get("publication"))

    if plan.get("version") == 3:
        report["review"]=rt.audit(out,plan,report)
        report["verification"]["ok"] &= report["review"]["ok"] and not report["unannotated_pages"]
    pub = report.get("publication") or {}
    if not pub.get("present"):
        print("ERROR: plan 缺少 publication 块（发布日期 / 发布平台或来源 / 期刊类型）。",
              file=sys.stderr)
    elif pub.get("missing_fields"):
        print("ERROR: publication 缺少必填字段：" + "、".join(pub["missing_fields"]),
              file=sys.stderr)
    if pub.get("unconfirmed_fields"):
        print("NOTE: 以下字段标注为未提供/待确认，请勿擅自补全：" +
              "、".join(pub["unconfirmed_fields"]), file=sys.stderr)

    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)

    print(json.dumps(report, ensure_ascii=False, indent=2))
    if not report["verification"]["ok"] or report["missing_page"]:
        sys.exit(2)


if __name__ == "__main__":
    main()
