#!/usr/bin/env python3
"""Programmatically assemble the institutional Initiating Coverage DOCX draft for ConocoPhillips (NYSE: COP).

Reads verified cached values directly from COP_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 prose (parsed cleanly with zero raw markdown tokens), Task 3 valuation narrative,
and all 22 300-DPI PNG charts (<= 6.0" width) into COP_Initiation_Report_2026-11-30.docx.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COP_DIR = REPO_ROOT / "research/companies/COP"
DATA_DIR = COP_DIR / "data"
MODEL_PATH = COP_DIR / "models/COP_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COP_DIR / "reports/COP_Research_Document_2026-11-30.md"
VALUATION_MD = COP_DIR / "reports/COP_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COP_DIR / "reports/charts"
OUT_DOCX = COP_DIR / "reports/COP_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"
GREEN_HEX = "1E6B38"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x38)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_field(run, instruction: str):
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_font = OxmlElement("w:rFonts")
    r_font.set(qn("w:ascii"), "Calibri")
    r_font.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_font, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_md_tokens(text: str) -> str:
    """Remove any stray markdown formatting markers cleanly."""
    t = re.sub(r"`([^`]*)`", r"\1", text)
    t = t.replace("**", "").replace("__", "")
    # Remove single italic asterisks around words (preserve arithmetic * if surrounded by spaces)
    t = re.sub(r"(?<!\s)\*([^\*\n]+?)\*(?!\s)", r"\1", t)
    t = re.sub(r"(^|\s)\*([^\*\n]+?)\*(\s|[.,;:)\]])", r"\1\2\3", t)
    return t.strip()


def add_rich_paragraph(doc, text: str, size_pt: float = 9.5, space_after: float = 4.5, bullet: bool = False):
    """Render inline **bold** and *italic* cleanly into native Word runs (zero raw markdown)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bullet:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        rb = p.add_run("■  ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.5)
        rb.font.color.rgb = NAVY_RGB

    # Clean backticks first
    cleaned = re.sub(r"`([^`]*)`", r"\1", text)
    # Tokenize **bold** segments cleanly
    parts = re.split(r"(\*\*[^*]+\*\*)", cleaned)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        seg = part[2:-2] if is_bold else part
        # Also split *italic* inside non-bold segments
        subparts = re.split(r"(\*[^*\s][^*]*?\*)", seg) if not is_bold else [seg]
        for sp in subparts:
            if not sp:
                continue
            is_ital = (not is_bold) and sp.startswith("*") and sp.endswith("*") and len(sp) > 2
            txt = sp[1:-1] if is_ital else sp
            txt = txt.replace("**", "").replace("__", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(size_pt)
            r.font.bold = is_bold
            r.font.italic = is_ital
            r.font.color.rgb = DARK_RGB
    return p


def add_section_heading(doc, text: str, level: int = 1):
    if level == 1:
        p = doc.add_heading(level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(strip_md_tokens(text))
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    elif level == 2:
        p = doc.add_heading(level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(strip_md_tokens(text))
        r.font.name = "Calibri"
        r.font.size = Pt(11.0)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    else:
        p = doc.add_heading(level=3)
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(strip_md_tokens(text))
        r.font.name = "Calibri"
        r.font.size = Pt(10.0)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
        return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *, bold_rows: set[int] | None = None, font_pt: float = 8.0, col_widths: list[float] | None = None, source: str | None = None):
    bold_rows = bold_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(strip_md_tokens(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_pt)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        r_trPr = row_obj._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_b = i in bold_rows
        bg = TOTAL_HEX if is_b else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            raw_s = str(val)
            cell_bold = is_b or (raw_s.startswith("**") and raw_s.endswith("**"))
            r = p.add_run(strip_md_tokens(raw_s))
            r.font.name = "Calibri"
            r.font.size = Pt(font_pt)
            r.font.bold = cell_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(5)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def parse_markdown_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown file by ## headers into {header: [lines]}."""
    sections: dict[str, list[str]] = {}
    curr = "_preamble"
    sections[curr] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            curr = ln[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(ln)
    return sections


def render_md_lines(doc, lines: list[str], *, font_pt: float = 9.5):
    """Convert markdown lines (subheadings, bullets, pipe tables, paragraphs) cleanly into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("> "):
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        # Pipe table block
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            b_idx = set()
            while i < n and lines[i].strip().startswith("|"):
                cols = [c.strip() for c in lines[i].strip("|").split("|")]
                if len(cols) == len(hdrs):
                    if cols[0].startswith("**") and cols[0].endswith("**"):
                        b_idx.add(len(t_rows))
                    t_rows.append(cols)
                i += 1
            add_styled_table(doc, hdrs, t_rows, bold_rows=b_idx, font_pt=7.8)
            continue
        # Bullet or numbered list
        if re.match(r"^[-*]\s+", ln):
            add_rich_paragraph(doc, re.sub(r"^[-*]\s+", "", ln), size_pt=font_pt, space_after=3.5, bullet=True)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_rich_paragraph(doc, ln, size_pt=font_pt, space_after=3.8, bullet=False)
            i += 1
            continue
        # Italic source caption lines
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(strip_md_tokens(ln))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        add_rich_paragraph(doc, ln, size_pt=font_pt, space_after=4.5)
        i += 1


def fmt_m(val, dec=0) -> str:
    if val is None:
        return "-"
    v = float(val)
    if dec == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def fmt_p(val) -> str:
    return "-" if val is None else f"${float(val):,.2f}"


def fmt_pct(val, dec=1) -> str:
    return "-" if val is None else f"{float(val)*100:.{dec}f}%"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text(encoding="utf-8"))

    doc = Document()

    # Page layout: US Letter, 0.75" left/right margins (7.0" printable width; charts <= 6.0" centered cleanly!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CONOCOPHILLIPS (NYSE: COP)  |  INITIATING COVERAGE (DRAFT)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GREY_RGB

        # Running Footer (Mandatory Draft Banner + Page X of Y)
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8.0)
        fr1.font.bold = True
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.0)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8.0)
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(8.0)
        add_field(r_np, "NUMPAGES")

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    curr_px = float(ws_w["C6"].value)
    tgt_raw = float(ws_v["B8"].value)
    tgt_rnd = float(ws_v["B9"].value)
    ret_pct = float(ws_v["B10"].value) * 100.0
    tot_ret = float(ws_v["B11"].value) * 100.0
    rating = str(ws_v["B7"].value)
    mcap_b = float(ws_w["C11"].value) / 1000.0
    ev_b = float(ws_c["G5"].value) / 1000.0
    wacc_pct = float(ws_w["C30"].value) * 100.0

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft warning banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9.0)
    br.font.bold = True
    br.font.color.rgb = WHITE_RGB

    # Main Title Banner + Rating Box
    t_tbl = doc.add_table(rows=1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = t_tbl.rows[0].cells[0], t_tbl.rows[0].cells[1]
    c_left.width, c_right.width = Inches(4.7), Inches(2.3)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, GREEN_HEX)
    set_cell_margins(c_left, top=90, bottom=90, left=110, right=90)
    set_cell_margins(c_right, top=90, bottom=90, left=90, right=90)

    p1 = c_left.paragraphs[0]
    p1.paragraph_format.space_after = Pt(2)
    r = p1.add_run("INITIATING COVERAGE  |  ENERGY — GLOBAL E&P")
    r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    p2 = c_left.add_paragraph()
    p2.paragraph_format.space_after = Pt(2)
    r = p2.add_run("ConocoPhillips (NYSE: COP)")
    r.font.name = "Calibri"; r.font.size = Pt(19.0); r.font.bold = True; r.font.color.rgb = WHITE_RGB
    p3 = c_left.add_paragraph()
    p3.paragraph_format.space_after = Pt(0)
    r = p3.add_run("Pure-Play Upstream Giant Approaching a $7B Multi-Year Free Cash Flow Inflection")
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.italic = True; r.font.color.rgb = WHITE_RGB

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_after = Pt(1)
    r = pr1.add_run(f"RATING: {rating.upper()}")
    r.font.name = "Calibri"; r.font.size = Pt(14.5); r.font.bold = True; r.font.color.rgb = WHITE_RGB
    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(1)
    r = pr2.add_run(f"12M Price Target: ${tgt_rnd:.0f}")
    r.font.name = "Calibri"; r.font.size = Pt(12.0); r.font.bold = True; r.font.color.rgb = WHITE_RGB
    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr3.paragraph_format.space_after = Pt(0)
    r = pr3.add_run(f"Price: ${curr_px:.2f} | Upside: {ret_pct:+.1f}% ({tot_ret:+.1f}% Total)")
    r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = WHITE_RGB

    # Metadata Strip (2 clean rows so Current Price sits cleanly in its own cell!)
    meta_grid = [
        [
            "Report Date: 2026-11-30",
            f"Current Price: ${curr_px:.2f}",
            f"Market Cap: ${mcap_b:.1f}B",
            "Div. Yield: 2.72% ($3.72/sh)",
            "Analyst: [ANALYST NAME — REVIEW REQUIRED]",
        ],
        [
            "Market Close: 2026-11-27",
            "52W Range: $86.40 – $154.28",
            f"Enterprise Value: ${ev_b:.1f}B",
            "Credit: Fitch A / Moody's A2 / S&P A-",
            f"WACC: {wacc_pct:.2f}% | Term. g: 2.00%",
        ],
    ]
    m_tbl = doc.add_table(rows=2, cols=5)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(m_tbl)
    for r_idx, row_vals in enumerate(meta_grid):
        for j, txt in enumerate(row_vals):
            c = m_tbl.rows[r_idx].cells[j]
            set_cell_shading(c, SUB_HEX if r_idx == 0 else ZEBRA_HEX)
            set_cell_margins(c, top=32, bottom=32, left=50, right=50)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = "Calibri"; r.font.size = Pt(7.6); r.font.bold = (r_idx == 0 and j in (1, 2)); r.font.color.rgb = DARK_RGB

    # Page 1 Investment Thesis Bullets (4 crisp quantified bullets)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(5)
    p_th.paragraph_format.space_after = Pt(2)
    r = p_th.add_run("INVESTMENT SUMMARY — INITIATING AT BUY WITH $169 PRICE TARGET (+23.5% / +26.3% TOTAL RETURN)")
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating Coverage at Buy ($169 Target; +23.5% Price / +26.3% Total Return):** At **$136.80/sh** (5.8x LTM EV/EBITDA; 7.4x EV/DACF), ConocoPhillips trades at a 1.8x–3.0x discount to Chevron (7.6x) and ExxonMobil (8.8x) despite owning the industry's deepest sub-$40/bbl pure-play resource base (>20B BOE; 7,637 MMBOE proved reserves, 84% OECD). Our blended 50% DCF Perpetuity ($186.56) / 25% DCF Exit Multiple ($160.95) / 25% Trading Comps ($142.86) valuation yields **$169/sh** under conservative mid-cycle oil normalization ($70/bbl WTI / $75/bbl Brent).",
        "**Self-Funded ~$7B Free Cash Flow Inflection by 2029–2030:** Peak major-project spending ($12.0B FY26E CapEx) steps down to ~$10.2B by FY30E precisely as **Alaska Willow** (>75% module fabrication complete; early 2029 first oil ramping to ~145 MBOED net ANS crude) and **Qatar NFE/NFS + Port Arthur LNG Phase 1** (30% equity; 2027 startup) ramp—expanding annual FCF from $7.2B (FY25A) and $12.9B (FY27E) to **$18.1B by FY30E** even as WTI normalizes $14.50/bbl below 2026 levels.",
        "**>$2.0B Synergies/Cost Cuts, $5.0B Divestitures Complete & 13 MTPA LNG Expansion:** COP doubled Marathon Oil synergies to >$1.0B run-rate in 2025, completed its $5.0B non-core disposition program by Q3 2026 ($3.25B FY25 + $1.76B 9M26), is executing >$1.0B of incremental YE26 cost/margin reductions (lowering unit OpEx from $13.14 to $10.95/BOE), and scaled commercial LNG offtake to 13 MTPA.",
        "**Peer-Leading Capital Returns & Seamless Leadership Succession:** Raised its ordinary dividend **+11% to $0.93/quarter ($3.72/yr)** in Q3 2026 while returning $8.47B in 9M 2026 (~45% CFO target, rising to 55%–60% post-Willow), backed by $9.93B unrestricted cash (0.44x Net Debt/LTM EBITDA; Fitch A / Moody's A2 / S&P A-) and smooth Sept. 1, 2026 internal CEO/CFO succession (Andy O'Brien / Konnie Haynes-Welsh).",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, b, size_pt=7.9, space_after=1.8, bullet=True)

    # Page 1 Figure 1 (compact height for crisp single-page fit including full 8-row Summary Financials table)
    add_chart(
        doc, "chart_01_stock_price_performance.png",
        "Figure 1 — ConocoPhillips (NYSE: COP) 24-Month Stock Price & Relative Performance vs. Energy Benchmarks",
        "NYSE / yfinance through 2026-11-27; Target Price per COP Financial Model [ASSUMPTION].",
        width_in=4.30,
    )

    # Page 1 Financial Summary Table (FY23A–FY28E)
    p1_cols = [3, 4, 5, 7, 8, 9]
    p1_hdrs = ["Summary Financials ($M, ex EPS/MBOED)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Benchmark WTI Crude ($/bbl)", *[fmt_p(ws_rev.cell(6, c).value) for c in p1_cols]],
        ["Worldwide Production (MBOED)", *[fmt_m(ws_rev.cell(24, c).value) for c in p1_cols]],
        ["Total Revenues (Sales & Other Operating)", *[fmt_m(ws_is.cell(5, c).value) for c in p1_cols]],
        ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(35, c).value) for c in p1_cols]],
        ["GAAP Net Income", *[fmt_m(ws_is.cell(28, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($/sh)", *[fmt_p(ws_is.cell(32, c).value) for c in p1_cols]],
        ["Cash Flow from Operations (CFO)", *[fmt_m(ws_cf.cell(14, c).value) for c in p1_cols]],
        ["Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf.cell(21, c).value) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, bold_rows={2, 3, 5, 7}, font_pt=7.5,
        source="FY2025 Form 10-K, Q3 2026 Form 10-Q, COP_Financial_Model_2026-11-30.xlsx (Base Case) [ASSUMPTION]."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    p_tn = doc.add_paragraph()
    r_tn = p_tn.add_run(
        "Report Architecture: Section 1 presents our Investment Thesis, Catalysts & Key Risks; "
        "Section 2 delivers our comprehensive Company 101, Asset Portfolio, Industry & Competitive Analysis; "
        "Section 3 details Historical Financials, Projection Assumptions & Bear/Base/Bull Scenarios; "
        "Section 4 provides Multi-Methodology Valuation (DCF Perpetuity, DCF Exit Multiple & 10-Peer Trading Comps); "
        "followed by Extended Model Schedules (Appendix A), Data Sources & References (Appendix B), and Mandatory Disclosures (Appendix C)."
    )
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.8); r_tn.font.italic = True; r_tn.font.color.rgb = GREY_RGB
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & KEY RISKS
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis, Catalysts & Key Risks", level=1)
    add_rich_paragraph(
        doc,
        "We initiate coverage on **ConocoPhillips (NYSE: COP)** with a **Buy** rating and a 12-month price target of **$169 per share** "
        "(exact blended value: **$169.23**), representing **+23.5% price upside** and **+26.3% total return** including COP's newly raised **$3.72/share (2.72% yield)** "
        "annualized ordinary dividend from the November 27, 2026 closing price of **$136.80**. Our constructive view rests on a clear disconnect between "
        "ConocoPhillips's market valuation (**5.8x LTM EV/EBITDA**, a 1.8x–3.0x discount to Chevron and ExxonMobil) and the visible, self-funded "
        "**~$7 billion multi-year free cash flow inflection** poised to materialize through 2029–2030—even under disciplined mid-cycle oil price normalization (**$70/bbl WTI / $75/bbl Brent**)."
    )

    add_section_heading(doc, "Four Core Investment Pillars", level=2)
    pillars = [
        "**Pillar 1 — Self-Funded ~$7B Free Cash Flow Inflection (2026–2030):** Unlike short-cycle shale peers facing flat maintenance capital profiles, COP is nearing the crest of a multi-year major-project capital cycle ($12.55B FY25A; $12.00B FY26E guidance). As **Alaska Willow** ($8.5B–$9.0B total capital; >75% module fabrication complete as of Q3 2026) and **equity LNG projects** ($3.4B total across Qatar NFE/NFS and Port Arthur LNG Phase 1) roll off, annual CapEx steps down toward **$10.2B by FY2030E** simultaneously with early-2029 Willow first oil (~145 MBOED net ANS crude) and LNG startups—lifting Base Case FCF from **$7.24B (FY25A)** and **$12.90B (FY27E)** to **$18.07B by FY2030E**.",
        "**Pillar 2 — Proven Marathon Oil Integration & >$2.0B Structural Cost/Synergy Delivery:** Following its November 2024 $22.5B acquisition of Marathon Oil, COP doubled run-rate synergies to **>$1.0B** in 2025 (plus ~$1.0B one-time tax benefits), achieved its expanded **$5.0B non-core divestiture target** ahead of year-end 2026 ($3.25B in FY25 + $1.76B in 9M 2026), and launched **>$1.0B in additional YE2026 structural cost ($0.8B) and margin ($0.2B) improvements**. Our model projects consolidated unit operating costs declining from **$13.14/BOE (FY25A)** to **$10.95/BOE (FY30E)**.",
        "**Pillar 3 — Category-of-One Pure-Play Scale, >20B BOE Sub-$40 Inventory & 13 MTPA LNG:** With **7,637 MMBOE** of SEC proved reserves (84% in OECD countries), >20B BOE of sub-$40/bbl resource depth, record Lower 48 completion efficiency (+15% YoY Permian pumping hours in Q3'26), low-decline 100%-owned Surmont oil sands (Pads 104W-A/B ahead of schedule), and **13 MTPA** of commercial LNG offtake paired with ~6.7 MTPA European regasification capacity, COP possesses multi-decade inventory longevity unmatched by U.S. shale independents.",
        "**Pillar 4 — Fortress Single-A Balance Sheet, 45%–60% CFO Returns & Leadership Continuity:** Backed by Fitch `A` / Moody's `A2` / S&P `A-` (Stable) credit ratings, **$9,929M** of unrestricted cash and short-term investments (`0.44x` Net Debt/LTM EBITDA), and a smooth September 1, 2026 internal C-suite transition (CEO Andy O'Brien, CFO Konnie Haynes-Welsh, Executive Chair Ryan Lance), COP raised its ordinary dividend **+11% to $0.93/qtr** in Q3 2026 and is on pace to return **~45% of CFO in 2026**, expanding toward **55%–60% of CFO ($14.7B–$17.0B/yr)** in FY29E–FY30E.",
    ]
    for p_txt in pillars:
        add_rich_paragraph(doc, p_txt, size_pt=9.3, space_after=4.0, bullet=True)

    add_section_heading(doc, "Key Catalysts & Disconfirming Evidence", level=2)
    cat_hdrs = ["Expected Timing", "Catalyst / Milestone", "Thesis Impact & Monitoring Metric"]
    cat_rows = [
        ["Q4 2026 / YE2026", "Kirkuk (Iraq) 42% JV close ($0.4B) & YE26 cost-cut audit", "Confirms >$1.0B incremental structural cost/margin savings and low-capex conventional additions"],
        ["Early Feb. 2027", "Q4 2026 Earnings & FY2027 Capital/Production Guidance", "First full-year budget under CEO Andy O'Brien; validates CapEx step-down (~$11.5B) & buybacks"],
        ["Mid-2027", "Alaska Willow Processing Module Sealift to North Slope", "Major physical de-risking event locking in early-2029 first oil schedule (>75% fabricated Q3'26)"],
        ["H2 2027", "Port Arthur LNG Phase 1 Startup (30% Equity) & NFE Ramp", "Initiates equity LNG cash distribution inflection & sharp decline in LNG project capital"],
        ["Early 2029", "Willow First Oil (~180 MBD Gross / ~145 MBOED Net Peak)", "Unlocks ~$4B incremental annual FCF step-up completing COP's ~$7B multi-year FCF bridge"],
    ]
    add_styled_table(doc, cat_hdrs, cat_rows, font_pt=8.2, col_widths=[1.2, 2.5, 3.3], source="ConocoPhillips Q3 2026 Form 10-Q & Form 8-K (filed 2026-11-05).")

    add_rich_paragraph(
        doc,
        "**Disconfirming Evidence & Downgrade Triggers:** Our Buy thesis would be invalidated by: (1) sustained crude oil deflation below **$58–$60/bbl WTI** "
        "(our Bear Case yields **$109.98/sh**, -19.6%) from OPEC+ quota breakdown or global recession; (2) material **Willow cost overruns (>$10.5B)** or a 2027 sealift delay pushing first oil past 2029; "
        "(3) physical infrastructure damage or prolonged Strait of Hormuz transit disruption to **Qatar LNG** investments ($2.56B carrying value); or (4) capital discipline erosion via dilutive peak-cycle M&A."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 — BUSINESS, PORTFOLIO, INDUSTRY & COMPETITORS (Task 1 Verbatim Integration + Charts)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Pure-Play Global E&P Profile, Industry & Competitive Landscape", level=1)

    res_sections = parse_markdown_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    # Map Task 1 sections with inline Task 4 charts
    t1_flow = [
        ("1. Company Overview", "2.1 Company Overview & Pure-Play Upstream Architecture", None),
        ("2. Company History", "2.2 Corporate History & Strategic Evolution", None),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance (2026 Succession)", None),
        ("4. Products, Asset Portfolio & Cost-of-Supply Architecture", "2.4 Hydrocarbon Portfolio, Segments & Resource Architecture", [
            ("chart_06_production_by_segment_bridge.png", "Figure 6 — Worldwide Net Production Trajectory by Geographic Segment & Equity Affiliates (MBOED)", "FY2025 10-K, Q3 2026 8-K Ex. 99.2, COP Revenue Model (Base Case) [ASSUMPTION]."),
            ("chart_08_lower48_basin_production.png", "Figure 8 — Lower 48 Unconventional Production Breakdown by Basin (Q3 2026A: 1,517 MBOED)", "ConocoPhillips Q3 2026 Form 8-K Earnings Release (filed 2026-11-05)."),
            ("chart_07_proved_reserves_composition.png", "Figure 7 — YE2025 SEC Proved Reserves by Product (7,637 MMBOE) & Jurisdictional Quality (84% OECD)", "ConocoPhillips FY2025 Form 10-K (filed 2026-02-17, p. 3)."),
        ]),
        ("5. Customers, Commercial LNG & Go-to-Market Strategy", "2.5 Customers, Commercial Optimization & 13 MTPA LNG Strategy", None),
        ("6. Industry Overview", "2.6 Global Upstream Industry Overview & 2025–2026 Commodity Cycle", [
            ("chart_05_commodity_price_history_and_deck.png", "Figure 5 — Benchmark Commodity Deck (WTI, Brent, Henry Hub) & COP Realized Price Normalization ($/BOE)", "yfinance historical CL=F/BZ=F/NG=F through 2026-11-27; FY26E–FY30E Base Case deck [ASSUMPTION]."),
        ]),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Peer Positioning", None),
        ("8. Market Opportunity & Resource Runway", "2.8 Market Opportunity & Multi-Decade Resource Runway", None),
        ("9. Risk Assessment", "2.9 Comprehensive Risk Assessment (10 Risks Across 4 Categories)", None),
    ]
    for src_key, heading_lbl, charts_list in t1_flow:
        add_section_heading(doc, heading_lbl, level=2)
        if src_key in res_sections:
            render_md_lines(doc, res_sections[src_key], font_pt=9.2)
        if charts_list:
            for c_fn, c_cap, c_src in charts_list:
                add_chart(doc, c_fn, c_cap, c_src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Performance, Projection Assumptions & Scenario Analysis", level=1)

    add_section_heading(doc, "3.1 Historical Performance & 9M 2026 Inflection (FY2023A–LTM Q3 2026A)", level=2)
    add_rich_paragraph(
        doc,
        "ConocoPhillips's historical financial trajectory illustrates both its operational scale expansion and its direct, unhedged torque to global crude oil cycles. "
        "Across FY2023A–FY2025A, worldwide net production expanded **+30.1%** from **1,826 MBOED** to **2,375 MBOED**, catalyzed by the October 2023 buyout of TotalEnergies' 50% stake in Surmont "
        "and the November 22, 2024 acquisition of Marathon Oil. Despite lower 2025 crude benchmarks (WTI averaged **$64.74/bbl** vs. **$75.76/bbl** in FY24), higher volumes lifted FY2025A consolidated sales "
        "by +7.7% YoY to **$58,944M** while generating **$19,796M** of CFO and **$7,243M** of Free Cash Flow after **$12,553M** of peak major-project CapEx (FY2025 Form 10-K)."
    )
    add_rich_paragraph(
        doc,
        "In **9M 2026A**, Middle East geopolitical hostilities pushed benchmark WTI to an average of **$85.29/bbl** (Brent **$91.48/bbl**), driving COP's consolidated crude realization up +33.4% to **$87.46/bbl** "
        "(peaking at **$99.47/bbl** in Q2 2026). Nine-month consolidated sales surged +19.3% YoY to **$54,357M** (**LTM Q3 2026A: $67,749M**), GAAP Net Income jumped +54.5% YoY to **$10,115M ($8.32 diluted EPS; LTM $9.49)**, "
        "and 9M CFO reached **$18,924M** (**LTM $23,242M**), enabling **$8,471M** of shareholder returns ($5,407M buybacks + $3,064M dividends) alongside a balance-sheet cash build to **$9,929M** unrestricted cash and short-term investments."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Sales & Operating Revenues ($B) & YoY Growth (%) (FY23A–FY30E)", "FY2025 10-K, Q3 2026 10-Q, COP Income Statement (Base Case) [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Worldwide Production by Hydrocarbon Product & Equity Affiliates (MBOED, FY23A–FY30E)", "FY2025 10-K, Q3 2026 8-K Ex. 99.2, COP Revenue Model (Base Case) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Sales & Operating Revenues by Geographic Segment ($B, FY23A–FY30E)", "FY2025 10-K Note 22, Q3 2026 10-Q Note 18, COP Revenue Model [ASSUMPTION].")

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_rich_paragraph(
        doc,
        "Rather than extrapolating 2026's geopolitical crude spike into perpetuity, our Base Case embeds disciplined **mid-cycle commodity normalization** alongside COP's contractual volume and cost-structure catalysts:"
    )
    assump_bullets = [
        "**Commodity Price Normalization:** Benchmark WTI transitions from **$84.50/bbl** in FY26E (anchoring 9M actuals + Q4 spot $83.08) to **$74.00/bbl** in FY27E, **$71.00/bbl** in FY28E, and **$70.00/bbl** mid-cycle in FY29E–FY30E (Dated Brent **$91.50 → $79.00 → $76.00 → $75.00/bbl**; Henry Hub **$3.15 → $3.75/MMBtu**). Consolidated blended realizations normalize from **$58.13/BOE (FY26E)** to **$50.90/BOE (FY30E)**.",
        "**Production & Willow Ramp (+4.0% CAGR FY26E–FY30E):** Worldwide net production rises from **2,306 MBOED (FY26E)** to **2,699 MBOED (FY30E)**, driven by disciplined +2.2%–2.5% annual Lower 48 unconventional growth (1,496 → 1,642 MBOED), **Alaska Willow first oil in early 2029** (+95 MBOED net FY29E → +145 MBOED net FY30E, lifting Alaska from 189 to 320 MBOED), Surmont Pad 104W-A/B & Montney recovery (155 → 180 MBOED), Kirkuk 42% JV additions in EMENA, and Qatar NFE/NFS equity affiliate recovery (185 → 270 MBOED).",
        "**Unit Cost Deflation & SBC Expensing Policy:** Reflecting >$1.0B of Marathon Oil synergies and >$1.0B of YE2026 structural cost/margin reductions ($0.8B OpEx/SG&A), unit production & operating costs decline from **$13.14/BOE (FY25A)** to **$10.95/BOE (FY30E)**. Third-party Purchased Commodities are modeled cleanly at **99.5%** of marketing resale revenue (eliminating phantom trading margins), and **Stock-Based Compensation ($340M–$360M/yr)** remains strictly expensed inside GAAP EBIT and DCF UFCF.",
        "**Major-Project CapEx Roll-Off & Capital Return Expansion:** Total CapEx declines from **$12,553M (FY25A)** and **$12,000M (FY26E guidance)** to **$11,500M (FY27E)**, **$11,000M (FY28E)**, **$10,300M (FY29E)**, and **$10,200M (FY30E)** as Willow ($2.40B → $0.20B) and equity LNG ($0.65B → $0.10B) spend concludes while sustaining capital supports a 2.7 MMBOED base. Capital returns step up from **45% of CFO (FY26E–FY27E)** to **55%–60% (FY29E–FY30E)**, funding ~8% annual ordinary dividend growth ($3.45 → $4.78/sh) plus **$7.7B–$11.9B/yr** of share repurchases by FY28E–FY30E.",
    ]
    for b in assump_bullets:
        add_rich_paragraph(doc, b, size_pt=9.1, space_after=3.5, bullet=True)

    # Full Consolidated Income Statement Table (extracted directly from Excel!)
    add_section_heading(doc, "3.3 Projected Consolidated Income Statement (FY2023A–FY2030E)", level=2)
    full_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    full_hdrs = ["Income Statement ($M, ex EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows_spec = [
        (5, "Total Revenues (Sales & Operating)", fmt_m, True),
        (6, "Equity in Earnings of Affiliates", fmt_m, False),
        (9, "Combined Rev, Equity & Other Income", fmt_m, True),
        (12, "Purchased Commodities", fmt_m, False),
        (13, "Production & Operating Expenses", fmt_m, False),
        (14, "SG&A Expenses (incl. SBC)", fmt_m, False),
        (15, "Exploration Expenses", fmt_m, False),
        (16, "DD&A", fmt_m, False),
        (18, "Production, Severance & Property Taxes", fmt_m, False),
        (22, "Operating Income (EBIT — SBC Exp.)", fmt_m, True),
        (24, "Interest & Debt Expense (Net Cap. Int.)", fmt_m, False),
        (25, "Income Before Income Taxes (EBT)", fmt_m, False),
        (26, "Income Tax Provision", fmt_m, False),
        (28, "Net Income (GAAP)", fmt_m, True),
        (35, "GAAP EBITDA (SBC Expensed)", fmt_m, True),
        (36, "GAAP EBITDA Margin (% of Sales)", fmt_pct, False),
        (37, "GAAP EBITDAX (+ Exploration)", fmt_m, False),
        (31, "Wtd-Avg Diluted Shares (M)", lambda v: fmt_m(v, 1), False),
        (32, "GAAP Diluted EPS ($/sh)", fmt_p, True),
    ]
    is_tbl_rows, is_bold = [], set()
    for idx_r, (r_num, lbl, fn, is_b) in enumerate(is_rows_spec):
        if is_b:
            is_bold.add(idx_r)
        is_tbl_rows.append([lbl, *[fn(ws_is.cell(r_num, c).value) for c in full_cols]])
    add_styled_table(doc, full_hdrs, is_tbl_rows, bold_rows=is_bold, font_pt=7.2,
                     source="FY2025 10-K, Q3 2026 10-Q, COP_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed) [ASSUMPTION].")

    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png", "Figure 9 — GAAP EBIT, EBITDA ($B) & EBITDA Margin (%) — SBC Strictly Expensed", "COP_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_unit_economics_per_boe.png", "Figure 10 — Upstream Unit Cost Deflation & Cash Margin Expansion ($/Consolidated BOE)", "COP_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION].")
    add_chart(doc, "chart_16_eps_and_share_count.png", "Figure 15 — GAAP Diluted EPS ($/sh) & Buyback-Driven Diluted Share Count Reduction (M)", "COP_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].")

    # Cash Flow & CapEx Inflection Section
    add_section_heading(doc, "3.4 Cash Flow Statement, CapEx Roll-Off & Capital Returns", level=2)
    cf_rows_spec = [
        (6, "Net Income (GAAP)", fmt_m, False),
        (7, "DD&A", fmt_m, False),
        (8, "Impairments, Dry Hole & ARO Accretion", fmt_m, False),
        (9, "Deferred Income Taxes", fmt_m, False),
        (13, "Changes in Operating Working Capital", fmt_m, False),
        (14, "Cash Flow from Operations (CFO)", fmt_m, True),
        (17, "Capital Expenditures & Investments", fmt_m, False),
        (18, "Proceeds from Asset Dispositions", fmt_m, False),
        (21, "Free Cash Flow (CFO - CapEx)", fmt_m, True),
        (22, "Debt-Adjusted Cash Flow (DACF)", fmt_m, False),
        (26, "Ordinary Dividends Paid", fmt_m, False),
        (27, "Share Repurchases", fmt_m, False),
        (34, "Total Shareholder Distributions", fmt_m, True),
        (35, "Shareholder Return (% of CFO)", fmt_pct, False),
        (33, "Ending Unrestricted Cash & Equiv.", fmt_m, True),
    ]
    cf_tbl_rows, cf_bold = [], set()
    for idx_r, (r_num, lbl, fn, is_b) in enumerate(cf_rows_spec):
        if is_b:
            cf_bold.add(idx_r)
        cf_tbl_rows.append([lbl, *[fn(ws_cf.cell(r_num, c).value) for c in full_cols]])
    add_styled_table(doc, ["Cash Flow Statement ($M)", *full_hdrs[1:]], cf_tbl_rows, bold_rows=cf_bold, font_pt=7.2,
                     source="FY2025 10-K, Q3 2026 10-Q, COP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].")

    add_chart(doc, "chart_12_fcf_inflection_bridge.png", "Figure 11 — Operating Cash Flow, Capital Spending & Free Cash Flow Inflection ($B)", "COP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_13_capex_cycle_rolloff.png", "Figure 12 — Major Project CapEx Cycle Peak (2025–2027) & Post-Willow Roll-Off ($B)", "COP_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION].")
    add_chart(doc, "chart_15_capital_returns_and_payout.png", "Figure 14 — Shareholder Capital Return Framework ($B & % of CFO vs. 30% Floor)", "COP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].")

    # Balance Sheet & Credit Strength Section
    add_section_heading(doc, "3.5 Balance Sheet, Liquidity & Single-A Credit Profile", level=2)
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 2026A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows_spec = [
        (6, "Cash & Cash Equivalents", fmt_m, False),
        (7, "Short-Term Investments", fmt_m, False),
        (11, "Total Current Assets", fmt_m, True),
        (12, "Investments & LT Receivables (JVs)", fmt_m, False),
        (13, "Net PP&E", fmt_m, False),
        (15, "Total Assets", fmt_m, True),
        (23, "Total Current Liabilities", fmt_m, False),
        (42, "Total Gross Debt (ST + LT)", fmt_m, True),
        (25, "ARO & Environmental Liabilities", fmt_m, False),
        (26, "Deferred Income Taxes", fmt_m, False),
        (29, "Total Liabilities", fmt_m, True),
        (37, "Total Stockholders' Equity", fmt_m, True),
        (39, "Balance Check (Assets - L&E)", lambda v: f"{float(v or 0):.2f}", False),
        (44, "Net Debt (Gross Debt - Unrestr. Cash)", fmt_m, True),
        (47, "Net Debt / GAAP EBITDA (x)", lambda v: f"{float(v):.2f}x", False),
    ]
    bs_tbl_rows, bs_bold = [], set()
    for idx_r, (r_num, lbl, fn, is_b) in enumerate(bs_rows_spec):
        if is_b:
            bs_bold.add(idx_r)
        bs_tbl_rows.append([lbl, *[fn(ws_bs.cell(r_num, c).value) for c in full_cols]])
    add_styled_table(doc, bs_hdrs, bs_tbl_rows, bold_rows=bs_bold, font_pt=7.2,
                     source="FY2025 10-K, Q3 2026 10-Q, COP_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = 0.00 all periods) [ASSUMPTION].")

    add_chart(doc, "chart_17_balance_sheet_and_leverage.png", "Figure 16 — Single-A Balance Sheet De-Leveraging & Liquidity Trajectory ($B)", "COP_Financial_Model_2026-11-30.xlsx (Balance Sheet tab) [ASSUMPTION].")
    add_chart(doc, "chart_18_debt_maturity_schedule.png", "Figure 17 — Manageable 5-Year Debt Maturity Wall (2026–2030) vs. $9.9B Unrestricted Cash", "FY2025 Form 10-K Note 7 (p. 90) & Q3 2026 Form 10-Q.")

    # Bear / Base / Bull Scenario Analysis
    add_section_heading(doc, "3.6 Bear / Base / Bull Scenario Analysis", level=2)
    add_rich_paragraph(
        doc,
        "Because ConocoPhillips maintains a 100% unhedged upstream revenue profile, we stress-test our integrated 3-statement model across three full commodity and operational scenarios "
        "controlled by a single live `Case` selector (`Scenarios!B4` = `1/2/3`, verified with Balance Sheet Check = `0.00` across all three cases):"
    )
    sc_hdrs = ["Scenario Metric (FY2030E / Valuation)", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_rows = [
        ["Mid-Cycle WTI / Brent Deck ($/bbl)", "$58.00 / $63.00", "$70.00 / $75.00", "$83.00 / $88.00"],
        ["Henry Hub Natural Gas ($/MMBtu)", "$2.85", "$3.75", "$4.50"],
        ["FY2030E Worldwide Production (MBOED)", f"{snap['bear']['mboed'][-1]:,.0f}", f"{snap['base']['mboed'][-1]:,.0f}", f"{snap['bull']['mboed'][-1]:,.0f}"],
        ["FY2030E Total Revenues ($M)", fmt_m(snap['bear']['sales'][-1]), fmt_m(snap['base']['sales'][-1]), fmt_m(snap['bull']['sales'][-1])],
        ["FY2030E GAAP EBITDA ($M)", fmt_m(snap['bear']['ebitda'][-1]), fmt_m(snap['base']['ebitda'][-1]), fmt_m(snap['bull']['ebitda'][-1])],
        ["FY2030E Free Cash Flow ($M)", fmt_m(snap['bear']['fcf'][-1]), fmt_m(snap['base']['fcf'][-1]), fmt_m(snap['bull']['fcf'][-1])],
        ["FY2030E GAAP Diluted EPS ($/sh)", fmt_p(snap['bear']['eps'][-1]), fmt_p(snap['base']['eps'][-1]), fmt_p(snap['bull']['eps'][-1])],
        ["Terminal Growth (g) / Exit EV/EBITDA", "1.50% / 5.5x", "2.00% / 6.5x", "2.50% / 7.5x"],
        ["DCF Perpetuity Intrinsic Value ($/sh)", fmt_p(snap['bear']['dcf_perp']), fmt_p(snap['base']['dcf_perp']), fmt_p(snap['bull']['dcf_perp'])],
        ["DCF Exit Multiple Intrinsic Value ($/sh)", fmt_p(snap['bear']['dcf_exit']), fmt_p(snap['base']['dcf_exit']), fmt_p(snap['bull']['dcf_exit'])],
        ["Blended 12M Target (50/25/25) ($/sh)", f"${snap['bear']['target_rounded']:.0f} ({snap['bear']['return_pct']:+.1f}%)", f"${snap['base']['target_rounded']:.0f} ({snap['base']['return_pct']:+.1f}%)", f"${snap['bull']['target_rounded']:.0f} ({snap['bull']['return_pct']:+.1f}%)"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, bold_rows={4, 5, 8, 10}, font_pt=8.0,
                     source="COP_Financial_Model_2026-11-30.xlsx (Scenarios & DCF tabs verified via LibreOffice across Cases 1, 2, 3) [ASSUMPTION].")
    add_chart(doc, "chart_14_scenario_ebitda_fcf_comparison.png", "Figure 13 — Bear / Base / Bull Scenario Operating & Free Cash Flow Trajectories (FY26E–FY30E)", "COP_Financial_Model_2026-11-30.xlsx (Scenarios tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    val_sections = parse_markdown_sections(VALUATION_MD.read_text(encoding="utf-8"))
    for k_sec, h_lbl, charts_sub in [
        ("1. Executive Valuation Summary & Recommendation", "4.1 Executive Valuation Summary & Recommendation", None),
        ("2. Capital Structure, Diluted Share Count & Enterprise Value Bridge", "4.2 Capital Structure, TSM Diluted Shares & Enterprise Value Bridge", None),
        ("4. Discounted Cash Flow (DCF) Valuation & WACC Build", "4.3 WACC Build & Discounted Cash Flow (DCF) Valuation (EOY Discounting)", [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($B & $/sh)", "COP_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.95%, g 2.00%, EOY t=5.0) [ASSUMPTION]."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — Live-Formula 5×5 DCF Sensitivity Heatmap: WACC vs. Terminal Growth g ($/sh)", "COP_Financial_Model_2026-11-30.xlsx (DCF tab C43:G47 live SUMPRODUCT grid) [ASSUMPTION]."),
        ]),
    ]:
        add_section_heading(doc, h_lbl, level=2)
        if k_sec in val_sections:
            render_md_lines(doc, val_sections[k_sec], font_pt=9.2)
        if charts_sub:
            for c_fn, c_cap, c_src in charts_sub:
                add_chart(doc, c_fn, c_cap, c_src)

    # Full 10-Peer Comparable Companies Table extracted directly from Excel!
    add_section_heading(doc, "4.4 Global E&P & Oil Major Comparable Company Analysis (25% Weight)", level=2)
    add_rich_paragraph(
        doc,
        "We benchmark ConocoPhillips against 10 active global E&P and Oil Major peers (`EOG`, `FANG`, `DVN` [combined with `CTRA` following their May 7, 2026 all-stock merger], "
        "`OXY`, `APA`, `OVV`, `CNQ`, `XOM`, `CVX`, `SHEL`) using live November 27, 2026 market data (`yfinance`; `CNQ` CAD financials converted at spot `CADUSD = 0.7020`). "
        "We evaluate E&P-core **EV/DACF** alongside **EV/EBITDA** and **P/CFPS** on normalized FY2027E mid-cycle cash flows:"
    )
    comp_hdrs_w = ["Company (Ticker)", "Price", "Mkt Cap ($B)", "EV ($B)", "EV / EBITDA", "EV / DACF", "P / CFPS", "Fwd P/E", "Div Yld"]
    comp_rows_w, comp_bold = [], {0, 13, 16}
    for r in list(range(5, 16)) + list(range(17, 23)):
        nm = str(ws_c.cell(r, 1).value)
        is_stat = r >= 17
        px_s = "-" if is_stat else fmt_p(ws_c.cell(r, 3).value)
        mc_s = "-" if is_stat else f"${float(ws_c.cell(r, 4).value)/1000:.1f}B"
        ev_s = "-" if is_stat else f"${float(ws_c.cell(r, 7).value)/1000:.1f}B"
        eb_s = f"{float(ws_c.cell(r, 12).value):.1f}x"
        da_s = f"{float(ws_c.cell(r, 13).value):.1f}x"
        pc_s = f"{float(ws_c.cell(r, 14).value):.1f}x"
        pe_s = f"{float(ws_c.cell(r, 15).value):.1f}x"
        dy_s = f"{float(ws_c.cell(r, 16).value)*100:.2f}%"
        comp_rows_w.append([nm, px_s, mc_s, ev_s, eb_s, da_s, pc_s, pe_s, dy_s])
    add_styled_table(doc, comp_hdrs_w, comp_rows_w, bold_rows=comp_bold, font_pt=7.5,
                     source="Live yfinance market data (2026-11-27); COP reflects Q3 2026 10-Q TSM bridge. Note: Coterra (CTRA) merged into Devon (DVN) May 7, 2026; Ovintiv (OVV) included as 10th active peer.")

    add_chart(doc, "chart_30_comps_ev_dacf_vs_ebitda.png", "Figure 20 — Global E&P & Oil Major Valuation Map: LTM EV/EBITDA vs. LTM EV/DACF", "COP_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; 2026-11-27).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 21 — Peer Multiples Comparison: LTM EV/EBITDA, LTM EV/DACF & P/CFPS", "COP_Financial_Model_2026-11-30.xlsx (Comparable Companies tab; 2026-11-27).")

    # Blended Valuation Summary & Football Field
    add_section_heading(doc, "4.5 Blended 12-Month Price Target & Valuation Football Field", level=2)
    if "6. Blended 12-Month Price Target & Scenario Cross-Check" in val_sections:
        render_md_lines(doc, val_sections["6. Blended 12-Month Price Target & Scenario Cross-Check"], font_pt=9.2)
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22 — ConocoPhillips (NYSE: COP) Valuation Football Field ($/share)", "COP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & NYSE Close 2026-11-27 [ASSUMPTION].")

    # =========================================================================
    # APPENDICES A, B, C (EXTENDED MODEL TABLES, CLICKABLE SOURCES, DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended WACC & Exit-Multiple Sensitivity Schedules", level=1)

    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury ^TNX, 2026-11-27)", f"{float(ws_w['C18'].value)*100:.2f}%", "Live ^TNX closing yield via yfinance"],
        ["Raw 10Y Through-Cycle Monthly Beta (COP vs. S&P 500)", f"{float(ws_w['C19'].value):.3f}x", "n = 120 mos (2016–2026); avoids 5Y oil-shock distortion (0.19)"],
        ["Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", f"{float(ws_w['C20'].value):.3f}x", "Standard institutional Blume mean-reversion"],
        ["Equity Risk Premium (ERP)", f"{float(ws_w['C21'].value)*100:.2f}%", "Institutional U.S. ERP benchmark [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta * ERP)", f"{float(ws_w['C22'].value)*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Rf + 91 bps A-/A2 Spread)", f"{float(ws_w['C24'].value)*100:.2f}%", "Fitch A / Moody's A2 / S&P A- (Stable)"],
        ["After-Tax Cost of Debt (23.0% U.S. Corporate Shield)", f"{float(ws_w['C26'].value)*100:.2f}%", "Kd * (1 - 23.0%)"],
        ["Gross Capitalization Weights (Equity / Gross Debt / Pref)", f"{float(ws_w['D11'].value)*100:.2f}% / {float(ws_w['D12'].value)*100:.2f}% / 0.00%", "$162,685M E + $23,262M D + $0M P = $185,947M"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_pct:.2f}%", "Gross-cap WACC linked to DCF tab (DCF_WACC)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows, bold_rows={4, 8}, font_pt=8.0,
                     source="COP_Financial_Model_2026-11-30.xlsx (WACC tab).")

    # 5x5 Exit Multiple Sensitivity Matrix from DCF!A51:G56
    ex_hdrs = ["WACC \\ Exit EV/EBITDA", *[f"{float(ws_d.cell(51, 3 + j).value):.1f}x" for j in range(5)]]
    ex_rows = []
    for i in range(5):
        w_lbl = f"{float(ws_d.cell(52 + i, 1).value)*100:.2f}%"
        vals = [fmt_p(ws_d.cell(52 + i, 3 + j).value) for j in range(5)]
        if i == 2:
            vals[2] = f"**[{vals[2]}]**"
        ex_rows.append([w_lbl, *vals])
    add_styled_table(doc, ex_hdrs, ex_rows, bold_rows={2}, font_pt=8.0,
                     source="COP_Financial_Model_2026-11-30.xlsx (DCF tab C52:G56 live SUMPRODUCT Exit Multiple grid; center = $160.95) [ASSUMPTION].")

    # Appendix B: Data Sources & References (Clickable SEC & Market Hyperlinks Only)
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    sources_list = [
        ("ConocoPhillips FY2025 Form 10-K (filed 2026-02-17)", "https://www.sec.gov/Archives/edgar/data/1163165/000116316526000009/cop-20251231.htm"),
        ("ConocoPhillips Q3 2026 Form 10-Q (filed 2026-11-05)", "https://www.sec.gov/Archives/edgar/data/1163165/000116316526000045/cop-20260930.htm"),
        ("ConocoPhillips Q3 2026 Form 8-K Earnings Release & Supplemental Operational Tables (filed 2026-11-05)", "https://www.sec.gov/Archives/edgar/data/1163165/000116316526000043/cop-20261105.htm"),
        ("ConocoPhillips Q2 2026 Form 10-Q (filed 2026-08-06)", "https://www.sec.gov/Archives/edgar/data/1163165/000116316526000032/cop-20260630.htm"),
        ("ConocoPhillips Q1 2026 Form 10-Q (filed 2026-04-30)", "https://www.sec.gov/Archives/edgar/data/1163165/000116316526000018/cop-20260331.htm"),
        ("ConocoPhillips Leadership Succession Form 8-K — Andy O'Brien CEO & Konnie Haynes-Welsh CFO (filed 2026-08-11)", "https://www.sec.gov/Archives/edgar/data/1163165/000110465926094062/tm2622739d1_8k.htm"),
        ("ConocoPhillips 2026 Definitive Proxy Statement Form DEF 14A (filed 2026-03-30)", "https://www.sec.gov/Archives/edgar/data/1163165/000110465926036366/tm2523177-3_def14a.htm"),
        ("ConocoPhillips 2026 Annual Meeting Vote Results Form 8-K (filed 2026-05-14)", "https://www.sec.gov/Archives/edgar/data/1163165/000110465926061130/tm2614551d1_8k.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — CIK 0001163165 (queried 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001163165.json"),
        ("Devon Energy & Coterra Energy Merger Completion Form 8-K (closed 2026-05-07)", "https://www.sec.gov/Archives/edgar/data/858470/000110465926057278/tm2613882d1_8k.htm"),
    ]
    for idx_s, (lbl, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        r0 = p.add_run(f"{idx_s}. {lbl}: ")
        r0.font.name = "Calibri"; r0.font.size = Pt(8.8); r0.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)
    add_rich_paragraph(
        doc,
        "11. Live Market Data, Commodity Futures (`CL=F`, `BZ=F`, `NG=F`), 10-Year U.S. Treasury Yield (`^TNX`), and Global Peer Multiples (`EOG`, `FANG`, `DVN`, `OXY`, `APA`, `OVV`, `CNQ`, `XOM`, `CVX`, `SHEL`): NYSE / Yahoo Finance (`yfinance`) as of Market Close **2026-11-27**.",
        size_pt=8.8, space_after=5.0
    )

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disc_items = [
        "**Draft Status Notice:** This document is staged exclusively as a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not undergone supervisory compliance review and must not be published, emailed, distributed externally, or relied upon for trading or portfolio execution without formal human analyst verification and sign-off.",
        "**No Investment Advice or Solicitation:** Nothing contained herein constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy or sell any security, derivative, or commodity instrument. Past performance is not indicative of future results; equity investments in unhedged exploration and production companies involve substantial risk of principal loss.",
        "**Methodology, [ASSUMPTION] & [UNSOURCED] Disclosures:** All historical financial statements are extracted directly from ConocoPhillips's audited SEC Form 10-K, unaudited Form 10-Q, Form 8-K, and SEC EDGAR XBRL CompanyFacts filings. All forward commodity price decks, production volumes, capital spending schedules, cost synergies, WACC parameters, and target multiples represent explicit analyst estimates tagged `[ASSUMPTION]`. Stock-Based Compensation is strictly expensed inside GAAP EBIT and DCF Unlevered Free Cash Flow. Operating equity affiliate investments ($9,242M carrying value) are excluded from the EV bridge ($0M) to prevent double-counting earnings and dividends already embedded inside consolidated EBIT and UFCF.",
        "**Rating Scale Definition:** Standardized 12-month expected price return thresholds: **Buy** (>= +15.0%), **Hold** (-10.0% to +15.0%), **Sell** (<= -10.0%).",
    ]
    for d_txt in disc_items:
        add_rich_paragraph(doc, d_txt, size_pt=8.5, space_after=4.0, bullet=True)

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT — PENDING SIGN-OFF"],
        ["Supervisory / Research Committee", "[SUPERVISORY REVIEW — PENDING]", "Report Date: 2026-11-30"],
        ["Deterministic Verification Suite", "recalc_xlsx.py | validate_dcf.py | verify_coverage.py", "Zero Formula Errors | Live SEC & Market Ground Truth"],
    ]
    add_styled_table(doc, ["Review Sign-Off Role", "Assigned Reviewer / Verification", "Status / Date"], sign_rows, font_pt=8.2)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX draft at {OUT_DOCX}")


if __name__ == "__main__":
    main()
