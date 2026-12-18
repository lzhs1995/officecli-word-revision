#!/usr/bin/env python3
"""
Parameterized Native OOXML Chinese Academic Journal / Report Word (.docx) Builder (RUC / CSSCI Standard).
Distilled from MS_LTA_CrossSurvey_20261213/01_code/10_build_academic_word_v2.py with all V2-R1-A4 fixes:
  1. Preserves empty leading/trailing Markdown table cells (exact single outer pipe trim, zero column shift).
  2. Case-insensitive <br> / <br/> / <BR> handling in BOTH width estimation and cell rendering.
  3. Adaptive font step-down (8.5 -> 8.0 -> 7.5 pt) + strict positive column floor (>= 360 dxa) so 9+ column
     wide tables with 11-char numeric tokens never compute negative column widths (e.g. -816 dxa).
  4. TableNote true single line-spacing (1.0), 100% explicit paragraph style binding (NO_PSTYLE == 0),
     pure black (#000000) three-line tables (top 1.5pt, header-bottom 0.75pt, bottom 1.5pt, zero vertical/inner-H lines),
     zero bold inside body prose, and optional --export-pdf clean-directory LibreOffice PDF sync + verification.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

import docx
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

BODY_WIDTH_DXA = 8312  # A4 21.00 cm - 2 * 3.17 cm = 14.66 cm = 8312 dxa
MIN_COL_FLOOR_DXA = 360
BLACK = RGBColor(0x00, 0x00, 0x00)

PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
    "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]


def set_rfonts(rPr, east_asia: str = "SimSun", ascii_font: str = "Times New Roman") -> None:
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:cs"), ascii_font)


def set_run_pure_black(run, east_asia: str = "SimSun", ascii_font: str = "Times New Roman",
                       size_pt: float = 12.0, bold: bool = False, italic: bool = False) -> None:
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = BLACK
    rPr = run._r.get_or_add_rPr()
    set_rfonts(rPr, east_asia=east_asia, ascii_font=ascii_font)


def normalize_pPr_order(pPr) -> None:
    rank = {qn(f"w:{name}"): idx for idx, name in enumerate(PPR_ORDER)}
    children = sorted(list(pPr), key=lambda el: rank.get(el.tag, 999))
    for ch in children:
        pPr.remove(ch)
    for ch in children:
        pPr.append(ch)


def set_para_indent(pPr, first_line_chars: int | None = None, first_line_dxa: int | None = None,
                    hanging_dxa: int | None = None, left_dxa: int | None = None) -> None:
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    for attr in ("w:firstLineChars", "w:firstLine", "w:hanging", "w:left"):
        if qn(attr) in ind.attrib:
            del ind.attrib[qn(attr)]
    if first_line_chars is not None:
        ind.set(qn("w:firstLineChars"), str(first_line_chars))
    if first_line_dxa is not None:
        ind.set(qn("w:firstLine"), str(first_line_dxa))
    if hanging_dxa is not None:
        ind.set(qn("w:hanging"), str(hanging_dxa))
    if left_dxa is not None:
        ind.set(qn("w:left"), str(left_dxa))
    normalize_pPr_order(pPr)


def set_outline_lvl(pPr, level: int) -> None:
    ol = pPr.find(qn("w:outlineLvl"))
    if ol is None:
        ol = OxmlElement("w:outlineLvl")
        pPr.append(ol)
    ol.set(qn("w:val"), str(level))
    normalize_pPr_order(pPr)


def configure_styles(doc: docx.Document) -> None:
    styles = doc.styles

    st_norm = styles["Normal"]
    st_norm.font.name = "Times New Roman"
    st_norm.font.size = Pt(12)
    st_norm.font.color.rgb = BLACK
    set_rfonts(st_norm.element.get_or_add_rPr(), "SimSun", "Times New Roman")

    st_title = styles["Title"]
    st_title.font.name = "Times New Roman"
    st_title.font.size = Pt(18)
    st_title.font.bold = True
    st_title.font.color.rgb = BLACK
    set_rfonts(st_title.element.get_or_add_rPr(), "SimHei", "Times New Roman")
    st_title.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st_title.paragraph_format.line_spacing = 1.0
    st_title.paragraph_format.space_before = Pt(12)
    st_title.paragraph_format.space_after = Pt(12)
    set_para_indent(st_title.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)
    pBdr = st_title.element.get_or_add_pPr().find(qn("w:pBdr"))
    if pBdr is not None:
        st_title.element.get_or_add_pPr().remove(pBdr)

    for hname, pt_sz, east_font, sp_b, sp_a, lvl in [
        ("Heading 1", 15, "SimHei", 12, 6, 0),
        ("Heading 2", 14, "SimSun", 8, 4, 1),
        ("Heading 3", 12, "SimSun", 6, 2, 2),
    ]:
        st_h = styles[hname]
        st_h.font.name = "Times New Roman"
        st_h.font.size = Pt(pt_sz)
        st_h.font.bold = True
        st_h.font.color.rgb = BLACK
        set_rfonts(st_h.element.get_or_add_rPr(), east_font, "Times New Roman")
        st_h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        st_h.paragraph_format.space_before = Pt(sp_b)
        st_h.paragraph_format.space_after = Pt(sp_a)
        st_h.paragraph_format.keep_with_next = True
        st_h.paragraph_format.line_spacing = 1.25
        set_outline_lvl(st_h.element.get_or_add_pPr(), lvl)
        set_para_indent(st_h.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)

    st_body = styles["Body Text"] if "Body Text" in styles else styles.add_style("Body Text", WD_STYLE_TYPE.PARAGRAPH)
    st_body.font.name = "Times New Roman"
    st_body.font.size = Pt(12)
    st_body.font.bold = False
    st_body.font.color.rgb = BLACK
    set_rfonts(st_body.element.get_or_add_rPr(), "SimSun", "Times New Roman")
    st_body.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    st_body.paragraph_format.line_spacing = 1.5
    st_body.paragraph_format.space_before = Pt(0)
    st_body.paragraph_format.space_after = Pt(0)
    set_para_indent(st_body.element.get_or_add_pPr(), first_line_chars=200, first_line_dxa=480)

    st_abs = styles.add_style("AbstractText", WD_STYLE_TYPE.PARAGRAPH)
    st_abs.base_style = st_body
    st_abs.paragraph_format.space_before = Pt(2)
    st_abs.paragraph_format.space_after = Pt(4)

    st_tcap = styles.add_style("TableCaption", WD_STYLE_TYPE.PARAGRAPH)
    st_tcap.font.name = "Times New Roman"
    st_tcap.font.size = Pt(10.5)
    st_tcap.font.bold = True
    st_tcap.font.color.rgb = BLACK
    set_rfonts(st_tcap.element.get_or_add_rPr(), "SimHei", "Times New Roman")
    st_tcap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st_tcap.paragraph_format.space_before = Pt(10)
    st_tcap.paragraph_format.space_after = Pt(4)
    st_tcap.paragraph_format.line_spacing = 1.0
    st_tcap.paragraph_format.keep_with_next = True
    set_para_indent(st_tcap.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)

    st_tnote = styles.add_style("TableNote", WD_STYLE_TYPE.PARAGRAPH)
    st_tnote.font.name = "Times New Roman"
    st_tnote.font.size = Pt(9.0)
    st_tnote.font.bold = False
    st_tnote.font.color.rgb = BLACK
    set_rfonts(st_tnote.element.get_or_add_rPr(), "SimSun", "Times New Roman")
    st_tnote.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    st_tnote.paragraph_format.space_before = Pt(3)
    st_tnote.paragraph_format.space_after = Pt(8)
    st_tnote.paragraph_format.line_spacing = 1.0  # Fixed V2-R1-A4: true single spacing
    set_para_indent(st_tnote.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)

    st_figp = styles.add_style("FigureParagraph", WD_STYLE_TYPE.PARAGRAPH)
    st_figp.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st_figp.paragraph_format.space_before = Pt(10)
    st_figp.paragraph_format.space_after = Pt(3)
    st_figp.paragraph_format.keep_with_next = True
    set_para_indent(st_figp.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)

    st_fcap = styles.add_style("FigureCaption", WD_STYLE_TYPE.PARAGRAPH)
    st_fcap.font.name = "Times New Roman"
    st_fcap.font.size = Pt(10.5)
    st_fcap.font.bold = True
    st_fcap.font.color.rgb = BLACK
    set_rfonts(st_fcap.element.get_or_add_rPr(), "SimHei", "Times New Roman")
    st_fcap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    st_fcap.paragraph_format.space_before = Pt(2)
    st_fcap.paragraph_format.space_after = Pt(4)
    st_fcap.paragraph_format.line_spacing = 1.0
    set_para_indent(st_fcap.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)

    st_bib = styles.add_style("Bibliography", WD_STYLE_TYPE.PARAGRAPH)
    st_bib.font.name = "Times New Roman"
    st_bib.font.size = Pt(10.5)
    st_bib.font.bold = False
    st_bib.font.color.rgb = BLACK
    set_rfonts(st_bib.element.get_or_add_rPr(), "SimSun", "Times New Roman")
    st_bib.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    st_bib.paragraph_format.space_before = Pt(0)
    st_bib.paragraph_format.space_after = Pt(2)
    st_bib.paragraph_format.line_spacing = 1.3
    set_para_indent(st_bib.element.get_or_add_pPr(), left_dxa=420, hanging_dxa=420)

    st_tc = styles.add_style("TableCellText", WD_STYLE_TYPE.PARAGRAPH)
    st_tc.font.name = "Times New Roman"
    st_tc.font.size = Pt(9.0)
    st_tc.font.bold = False
    st_tc.font.color.rgb = BLACK
    set_rfonts(st_tc.element.get_or_add_rPr(), "SimSun", "Times New Roman")
    st_tc.paragraph_format.space_before = Pt(0)
    st_tc.paragraph_format.space_after = Pt(0)
    st_tc.paragraph_format.line_spacing = 1.05
    set_para_indent(st_tc.element.get_or_add_pPr(), first_line_chars=0, first_line_dxa=0)


def set_table_borders_none(tbl) -> None:
    tblPr = tbl._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    tb = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        tb.append(el)
    tblPr.append(tb)


def set_cell_borders_pure_black(cell, top_sz: int | None = None, bottom_sz: int | None = None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcBorders"))
    if old is not None:
        tcPr.remove(old)
    tcBorders = OxmlElement("w:tcBorders")
    for side, sz in [("top", top_sz), ("left", None), ("bottom", bottom_sz), ("right", None)]:
        el = OxmlElement(f"w:{side}")
        if sz is None:
            el.set(qn("w:val"), "none")
            el.set(qn("w:sz"), "0")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "auto")
        else:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        tcBorders.append(el)
    tcPr.append(tcBorders)


def set_cell_margins(cell, top=50, bottom=50, left=60, right=60) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("left", left), ("bottom", bottom), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def parse_md_row(raw_ln: str) -> list[str]:
    """Trim at most ONE leading and ONE trailing pipe so empty edge cells (`| | A |`) never shift."""
    s_ln = raw_ln.strip()
    if s_ln.startswith("|"):
        s_ln = s_ln[1:]
    if s_ln.endswith("|"):
        s_ln = s_ln[:-1]
    return [c.strip() for c in s_ln.split("|")]


def compute_col_widths_and_font(headers: list[str], rows: list[list[str]],
                                total_dxa: int = BODY_WIDTH_DXA) -> tuple[list[int], float, int]:
    """
    Compute exact column widths summing to total_dxa with strict positive floors (>= MIN_COL_FLOOR_DXA).
    Closes V2-R1-A4:
      - Case-insensitive <br/> splitting in visual width measurement.
      - Adaptive font step-down (8.5 -> 8.0 -> 7.5 -> 7.0 pt) for dense 9+ column numeric tables.
      - Never subtracts any column below its positive floor (preventing -816 dxa bug).
    """
    ncols = len(headers)
    if ncols < 1:
        raise ValueError("Table must have at least 1 column")

    def vis_len(s: str) -> float:
        s_clean = re.sub(r"<br\s*/?>", "\n", s, flags=re.IGNORECASE).replace("**", "")
        mx = 0.0
        for part in s_clean.split("\n"):
            w = sum(1.85 if ord(ch) > 127 else 1.0 for ch in part.strip())
            mx = max(mx, w)
        return mx

    candidate_fonts = [8.5, 8.0, 7.5, 7.0] if ncols >= 8 else ([9.0, 8.5, 8.0] if ncols >= 6 else [10.0, 9.0])
    chosen_floors: list[int] | None = None
    chosen_font = candidate_fonts[0]
    chosen_h_lr = 35 if ncols >= 8 else 55
    weights = []
    max_num_toks = []

    for j in range(ncols):
        col_vals = [r[j].strip() for r in rows if j < len(r) and r[j].strip()]
        w = max(vis_len(headers[j]), max((vis_len(v) for v in col_vals), default=3.5))
        weights.append(min(max(w, 3.5), 30.0))
        mx_tok = 0
        for v in col_vals:
            for seg in re.split(r"<br\s*/?>", v, flags=re.IGNORECASE):
                seg_s = seg.strip()
                if re.fullmatch(r"[-+<>0-9.,/%()]+", seg_s):
                    mx_tok = max(mx_tok, len(seg_s))
        max_num_toks.append(mx_tok)

    for f_pt in candidate_fonts:
        h_lr = 24 if f_pt < 8.0 else (35 if ncols >= 8 else 55)
        hpad = 2 * h_lr
        floors = []
        for j in range(ncols):
            if max_num_toks[j] > 0:
                fl = max(MIN_COL_FLOOR_DXA, int(round(max_num_toks[j] * f_pt * 10.5)) + hpad + 16)
            else:
                fl = max(MIN_COL_FLOOR_DXA, 420 if ncols >= 8 else 480)
            floors.append(fl)
        if sum(floors) <= total_dxa:
            chosen_floors = floors
            chosen_font = f_pt
            chosen_h_lr = h_lr
            break

    if chosen_floors is None:
        # Proportional floor compression only if even 7.0pt numeric floors exceed page width, keeping >= MIN_COL_FLOOR_DXA
        if ncols * MIN_COL_FLOOR_DXA > total_dxa:
            raise ValueError(f"Too many columns ({ncols}) for body width {total_dxa} dxa (min floor {MIN_COL_FLOOR_DXA})")
        chosen_font = candidate_fonts[-1]
        chosen_h_lr = 20
        raw_fl = [
            max(MIN_COL_FLOOR_DXA, int(round(max_num_toks[j] * chosen_font * 9.8)) + 48)
            if max_num_toks[j] > 0 else MIN_COL_FLOOR_DXA
            for j in range(ncols)
        ]
        if sum(raw_fl) > total_dxa:
            avail_above = total_dxa - ncols * MIN_COL_FLOOR_DXA
            raw_above = sum(max(0, x - MIN_COL_FLOOR_DXA) for x in raw_fl)
            chosen_floors = [
                MIN_COL_FLOOR_DXA + (int(avail_above * max(0, x - MIN_COL_FLOOR_DXA) / raw_above) if raw_above > 0 else 0)
                for x in raw_fl
            ]
        else:
            chosen_floors = raw_fl

    # Strictly budget remaining slack above chosen_floors so NO column ever drops below chosen_floors[j]!
    rem = total_dxa - sum(chosen_floors)
    s_w = sum(weights)
    widths = [
        chosen_floors[j] + (int(round(rem * weights[j] / s_w)) if s_w > 0 else 0)
        for j in range(ncols)
    ]
    # Reconcile integer rounding residual strictly without violating chosen_floors
    diff = total_dxa - sum(widths)
    if diff > 0:
        best_j = max(range(ncols), key=lambda j: weights[j])
        widths[best_j] += diff
    elif diff < 0:
        need = -diff
        for j in sorted(range(ncols), key=lambda k: widths[k] - chosen_floors[k], reverse=True):
            if need <= 0:
                break
            can_cut = widths[j] - chosen_floors[j]
            if can_cut > 0:
                cut = min(can_cut, need)
                widths[j] -= cut
                need -= cut

    if sum(widths) != total_dxa or any(w < MIN_COL_FLOOR_DXA for w in widths):
        raise ValueError(f"Invalid table column widths computed: {widths} (sum={sum(widths)}, target={total_dxa})")
    return widths, chosen_font, chosen_h_lr


def add_pure_three_line_table(doc: docx.Document, headers: list[str], rows: list[list[str]], alignments: list[str]) -> list[int]:
    ncols = len(headers)
    col_widths, font_size, h_lr = compute_col_widths_and_font(headers, rows, BODY_WIDTH_DXA)

    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblW", "w:jc", "w:tblBorders", "w:tblLayout"):
        old_el = tblPr.find(qn(tag))
        if old_el is not None:
            tblPr.remove(old_el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(BODY_WIDTH_DXA))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    tblPr.append(jc)
    set_table_borders_none(tbl)
    tblLayout = OxmlElement("w:tblLayout")
    tblLayout.set(qn("w:type"), "fixed")
    tblPr.append(tblLayout)
    tblpr_order = [
        "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
        "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
        "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
    ]
    rank_tp = {qn(f"w:{nm}"): idx for idx, nm in enumerate(tblpr_order)}
    tp_children = sorted(list(tblPr), key=lambda el: rank_tp.get(el.tag, 999))
    for ch in tp_children:
        tblPr.remove(ch)
    for ch in tp_children:
        tblPr.append(ch)

    old_grid = tbl._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl._tbl.remove(old_grid)
    tblGrid = OxmlElement("w:tblGrid")
    for w in col_widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        tblGrid.append(gc)
    tblPr.addnext(tblGrid)

    trPr_h = tbl.rows[0]._tr.get_or_add_trPr()
    trPr_h.append(OxmlElement("w:tblHeader"))
    trPr_h.append(OxmlElement("w:cantSplit"))

    for j, htext in enumerate(headers):
        cell = tbl.cell(0, j)
        tcPr = cell._tc.get_or_add_tcPr()
        tcW = tcPr.find(qn("w:tcW"))
        if tcW is None:
            tcW = OxmlElement("w:tcW")
            tcPr.append(tcW)
        tcW.set(qn("w:w"), str(col_widths[j]))
        tcW.set(qn("w:type"), "dxa")
        set_cell_borders_pure_black(cell, top_sz=12, bottom_sz=6)
        set_cell_margins(cell, top=55, bottom=55, left=h_lr, right=h_lr)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

        p = cell.paragraphs[0]
        p.style = doc.styles["TableCellText"]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        segs = re.split(r"<br\s*/?>", htext.strip(), flags=re.IGNORECASE)
        for si, seg in enumerate(segs):
            if si > 0:
                p.add_run().add_break()
            clean_seg = seg.replace("**", "").strip()
            r = p.add_run(clean_seg)
            set_run_pure_black(r, east_asia="SimSun", size_pt=font_size, bold=True)

    n_data = len(rows)
    for i, rdata in enumerate(rows):
        if len(rdata) != ncols:
            raise ValueError(f"Table row column count mismatch: expected {ncols}, got {len(rdata)}: {rdata}")
        is_last = (i == n_data - 1)
        trPr_r = tbl.rows[i + 1]._tr.get_or_add_trPr()
        trPr_r.append(OxmlElement("w:cantSplit"))
        for j in range(ncols):
            val = rdata[j].strip()
            cell = tbl.cell(i + 1, j)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(col_widths[j]))
            tcW.set(qn("w:type"), "dxa")
            set_cell_borders_pure_black(cell, top_sz=None, bottom_sz=(12 if is_last else None))
            set_cell_margins(cell, top=42, bottom=42, left=h_lr, right=h_lr)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

            p = cell.paragraphs[0]
            p.style = doc.styles["TableCellText"]
            al = alignments[j] if j < len(alignments) else "left"
            p.alignment = (
                WD_ALIGN_PARAGRAPH.RIGHT if al == "right"
                else (WD_ALIGN_PARAGRAPH.CENTER if al == "center" else WD_ALIGN_PARAGRAPH.LEFT)
            )
            segs = re.split(r"<br\s*/?>", val, flags=re.IGNORECASE)
            for si, seg in enumerate(segs):
                if si > 0:
                    p.add_run().add_break()
                clean_seg = seg.replace("**", "").strip()
                r = p.add_run(clean_seg)
                set_run_pure_black(r, east_asia="SimSun", size_pt=font_size, bold=False)

    return col_widths


def add_header_footer(doc: docx.Document, short_title: str) -> None:
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True

    hp = sec.header.paragraphs[0]
    hp.style = doc.styles["TableCellText"]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pPr = hp._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"), "single")
    bot.set(qn("w:sz"), "4")
    bot.set(qn("w:space"), "2")
    bot.set(qn("w:color"), "000000")
    pBdr.append(bot)
    pPr.append(pBdr)
    normalize_pPr_order(pPr)
    rh = hp.add_run(short_title)
    set_run_pure_black(rh, east_asia="SimSun", size_pt=10.5)

    fhp = sec.first_page_header.paragraphs[0]
    fhp.style = doc.styles["TableCellText"]

    for ftr in (sec.footer, sec.first_page_footer):
        fp = ftr.paragraphs[0]
        fp.style = doc.styles["TableCellText"]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), "PAGE")
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        set_rfonts(rPr, "SimSun", "Times New Roman")
        col = OxmlElement("w:color")
        col.set(qn("w:val"), "000000")
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "20")
        rPr.append(col)
        rPr.append(sz)
        r.append(rPr)
        t = OxmlElement("w:t")
        t.text = "1"
        r.append(t)
        fld.append(r)
        fp._p.append(fld)


def export_synced_pdf(docx_path: Path, pdf_out: Path,
                      soffice_bin: str = "/Applications/LibreOffice.app/Contents/MacOS/soffice") -> dict:
    """Export fresh PDF in an isolated clean temp folder, verify via pdfinfo + pdftotext, then atomically place."""
    with tempfile.TemporaryDirectory(prefix="acad_pdf_export_") as tmp_out, \
         tempfile.TemporaryDirectory(prefix="lo_prof_") as lo_prof:
        env = dict(os.environ)
        env["HOME"] = lo_prof
        proc = subprocess.run(
            [soffice_bin, f"-env:UserInstallation=file://{lo_prof}", "--headless", "--convert-to", "pdf",
             "--outdir", tmp_out, str(docx_path)],
            capture_output=True, text=True, env=env,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF export failed (rc={proc.returncode}): {proc.stderr.strip()}")
        staged_pdf = Path(tmp_out) / (docx_path.stem + ".pdf")
        if not staged_pdf.exists() or staged_pdf.stat().st_size < 100:
            raise RuntimeError(f"Exported PDF missing or invalid: {staged_pdf}")
        pinfo = subprocess.run(["pdfinfo", str(staged_pdf)], capture_output=True, text=True)
        if pinfo.returncode != 0:
            raise RuntimeError(f"pdfinfo failed on exported PDF: {pinfo.stderr.strip()}")
        m_pg = re.search(r"^Pages:\s+([0-9]+)", pinfo.stdout, re.MULTILINE)
        pages = int(m_pg.group(1)) if m_pg else 0
        ptxt = subprocess.run(["pdftotext", str(staged_pdf), "-"], capture_output=True, text=True)
        if pages < 1 or ptxt.returncode != 0 or not re.sub(r"\s+", "", ptxt.stdout):
            raise RuntimeError(f"Exported PDF failed page/text verification (pages={pages})")
        pdf_out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(staged_pdf, pdf_out)
        return {"pdf_path": str(pdf_out), "bytes": pdf_out.stat().st_size, "pages": pages}


def build_academic_docx(md_path: Path, out_docx: Path, short_title: str | None = None,
                        export_pdf: bool = False, pdf_out: Path | None = None) -> dict:
    lines = md_path.read_text(encoding="utf-8").splitlines()
    base_dir = md_path.parent
    inferred_title = None
    for ln in lines:
        s = ln.strip()
        if s.startswith("# "):
            inferred_title = s[2:].strip()
            break
    header_title = short_title if short_title is not None else (inferred_title or md_path.stem)

    doc = docx.Document()
    configure_styles(doc)

    sec = doc.sections[0]
    sec.page_width = Cm(21.00)
    sec.page_height = Cm(29.70)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)
    add_header_footer(doc, header_title)

    i = 0
    n = len(lines)
    in_refs = False
    fig_count = 0
    tbl_count = 0

    while i < n:
        stripped = lines[i].strip()
        if not stripped or stripped == "---":
            i += 1
            continue

        if stripped.startswith("# "):
            p = doc.add_paragraph(style="Title")
            r = p.add_run(stripped[2:].strip())
            set_run_pure_black(r, east_asia="SimHei", size_pt=18.0, bold=True)
            i += 1
            continue

        if stripped.startswith("## "):
            htext = stripped[3:].strip()
            in_refs = (htext == "参考文献")
            p = doc.add_paragraph(style="Heading 1")
            r = p.add_run(htext)
            set_run_pure_black(r, east_asia="SimHei", size_pt=15.0, bold=True)
            i += 1
            continue

        if stripped.startswith("### "):
            htext = stripped[4:].strip()
            if re.match(r"^表\s*[\d\-]+", htext):
                htext_fmt = re.sub(r"^(表\s*[\d\-]+)\s+", r"\1　", htext)
                p = doc.add_paragraph(style="TableCaption")
                r = p.add_run(htext_fmt)
                set_run_pure_black(r, east_asia="SimHei", size_pt=10.5, bold=True)
            else:
                p = doc.add_paragraph(style="Heading 2")
                r = p.add_run(htext)
                set_run_pure_black(r, east_asia="SimSun", size_pt=14.0, bold=True)
            i += 1
            continue

        if stripped.startswith("#### "):
            htext = stripped[5:].strip()
            p = doc.add_paragraph(style="Heading 3")
            r = p.add_run(htext)
            set_run_pure_black(r, east_asia="SimSun", size_pt=12.0, bold=True)
            i += 1
            continue

        m_img = re.match(r"^!\[([^\]]*)\]\(([^\)]+)\)$", stripped)
        if m_img:
            cap, img_path_str = m_img.group(1).strip(), m_img.group(2).strip()
            img_path = Path(img_path_str)
            if not img_path.is_absolute():
                img_path = (base_dir / img_path).resolve()
            if not img_path.exists():
                raise FileNotFoundError(f"Missing figure file: {img_path}")
            fig_count += 1
            p_img = doc.add_paragraph(style="FigureParagraph")
            p_img.add_run().add_picture(str(img_path), width=Cm(14.4))

            cap_fmt = re.sub(r"^(图\s*[\d\-]+)\s+", r"\1　", cap)
            p_cap = doc.add_paragraph(style="FigureCaption")
            rc = p_cap.add_run(cap_fmt)
            set_run_pure_black(rc, east_asia="SimHei", size_pt=10.5, bold=True)
            i += 1
            continue

        if stripped.startswith("|") and i + 1 < n and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            headers = parse_md_row(stripped)
            sep_cells = parse_md_row(lines[i + 1])
            if len(sep_cells) != len(headers):
                raise ValueError(f"Table separator mismatch at line {i+2}: {len(sep_cells)} vs {len(headers)}")
            aligns = [
                "center" if (sc.startswith(":") and sc.endswith(":"))
                else ("right" if sc.endswith(":") else "left")
                for sc in sep_cells
            ]
            i += 2
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                r_cells = parse_md_row(lines[i])
                if len(r_cells) != len(headers):
                    raise ValueError(f"Table row mismatch at line {i+1}: {len(r_cells)} vs {len(headers)}")
                rows.append(r_cells)
                i += 1
            add_pure_three_line_table(doc, headers, rows, aligns)
            tbl_count += 1
            continue

        if stripped.startswith("注："):
            p = doc.add_paragraph(style="TableNote")
            r = p.add_run(stripped)
            set_run_pure_black(r, east_asia="SimSun", size_pt=9.0, bold=False)
            i += 1
            continue

        m_abs = re.match(r"^(摘\s*要：|关键词：)(.*)$", stripped)
        if m_abs:
            p = doc.add_paragraph(style="AbstractText")
            r_lbl = p.add_run(m_abs.group(1))
            set_run_pure_black(r_lbl, east_asia="SimHei", size_pt=12.0, bold=True)
            r_txt = p.add_run(m_abs.group(2).strip())
            set_run_pure_black(r_txt, east_asia="SimSun", size_pt=12.0, bold=False)
            i += 1
            continue

        if in_refs:
            p = doc.add_paragraph(style="Bibliography")
            r = p.add_run(stripped)
            set_run_pure_black(r, east_asia="SimSun", size_pt=10.5, bold=False)
            i += 1
            continue

        if "**" in stripped:
            raise ValueError(f"Zero-tolerance gate violated: bold markdown found in body prose: {stripped[:80]}")
        p = doc.add_paragraph(style="Body Text")
        r = p.add_run(stripped)
        set_run_pure_black(r, east_asia="SimSun", size_pt=12.0, bold=False)
        i += 1

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    summary = {
        "status": "OK",
        "docx_path": str(out_docx),
        "bytes": out_docx.stat().st_size,
        "tables": tbl_count,
        "figures": fig_count,
        "running_header": header_title,
    }
    if export_pdf:
        target_pdf = pdf_out if pdf_out is not None else out_docx.with_suffix(".pdf")
        summary["pdf_sync"] = export_synced_pdf(out_docx, target_pdf)
    return summary


def main() -> int:
    parser = argparse.ArgumentParser(description="Build CSSCI/RUC native OOXML academic Word (.docx) + optional synced PDF")
    parser.add_argument("--md", required=True, type=Path, help="Input Markdown manuscript path")
    parser.add_argument("--out", required=True, type=Path, help="Output .docx path")
    parser.add_argument("--short-title", default=None, help="Running header title (defaults to # Title in Markdown)")
    parser.add_argument("--export-pdf", action="store_true", help="Automatically export and verify synced同名 .pdf")
    parser.add_argument("--pdf-out", default=None, type=Path, help="Optional explicit PDF output path")
    args = parser.parse_args()
    res = build_academic_docx(args.md, args.out, short_title=args.short_title,
                              export_pdf=args.export_pdf, pdf_out=args.pdf_out)
    print(json.dumps(res, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
