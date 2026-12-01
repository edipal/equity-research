#!/usr/bin/env python3
"""
Programmatically Assemble Institutional Initiating Coverage Report (.docx)
for Take-Two Interactive Software, Inc. (NASDAQ: TTWO).

Integrates:
  - Audited model_snapshot.json (reconciled to TTWO_Financial_Model_2026-11-30.xlsx)
  - Task 1 prose (TTWO_Research_Document_2026-11-30.md) converted cleanly to Word styles
  - Task 3 valuation analysis & live tables
  - Task 4 300 DPI PNG charts (all <= 6.0" wide with sequential captions & sources)
  - Mandatory Data Sources (clickable hyperlinks) & Disclosures/Disclaimers Appendix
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
TTWO_DIR = REPO_ROOT / "research/companies/TTWO"
DATA_DIR = TTWO_DIR / "data"
REPORTS_DIR = TTWO_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

OUT_DOCX = REPORTS_DIR / "TTWO_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_GREY_HEX = "F2F2F2"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

with open(DATA_DIR / "model_snapshot.json") as f:
    SNAP = json.load(f)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, font_size: float = 9.5, color: RGBColor = DARK_RGB) -> None:
    """Convert inline markdown (***bold-italic***, **bold**, *italic*, `code`) cleanly to native Word runs with zero raw tokens."""
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = False
        clean = tok
        if tok.startswith("***") and tok.endswith("***") and len(tok) > 6:
            bold = True
            italic = True
            clean = tok[3:-3]
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            bold = True
            clean = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            italic = True
            clean = tok[1:-1]
        # Strip any leftover unmatched asterisks
        clean = clean.replace("**", "").replace("*", "")
        run = paragraph.add_run(clean)
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.bold = bold
        run.italic = italic


def add_h1(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        r.bold = True
    # Add bottom navy accent rule
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)


def add_h2(doc: Document, text: str) -> None:
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
        r.bold = True


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, bullet_char: str = "• ", font_size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(bullet_char)
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.color.rgb = NAVY_RGB
    r0.bold = True
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=45, right=45)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_bold = i in bold_rows or i in highlight_rows
        bg = TOTAL_HEX if i in highlight_rows else (LIGHT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=45, right=45)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def render_markdown_section(doc: Document, md_text: str) -> None:
    """Convert markdown prose, subheadings, bullets, and tables into clean native Word elements."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Skip top document banners / TOC already handled
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
            i += 1
        elif ln.startswith("## "):
            add_h1(doc, ln[3:].strip())
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            # Parse markdown table cleanly
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in ln.strip("|").split("|")]
            i += 2  # skip separator
            trows = []
            brows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells):
                    brows.add(len(trows))
                clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                if len(clean_cells) < len(hdrs):
                    clean_cells += [""] * (len(hdrs) - len(clean_cells))
                trows.append(clean_cells[: len(hdrs)])
                i += 1
            # Check if next line is italic source
            src_line = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=brows, font_size=7.6, source=src_line)
        elif ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet(doc, txt, bullet_char="• ")
            i += 1
        elif ln.startswith("*Source:") or ln.startswith("*DRAFT"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
        else:
            add_body(doc, ln)
            i += 1


def build_report() -> None:
    doc = Document()

    # Configure compact institutional Letter margins (0.65" left/right, 0.55" top/bottom -> 7.2" usable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Take-Two Interactive Software, Inc. (NASDAQ: TTWO) | November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.italic = True
        hr.font.color.rgb = MUTED_RGB

        # Running footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = MUTED_RGB
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Disclosures & Important Disclaimers | Page 1")
        fr_f1.font.name = "Calibri"
        fr_f1.font.size = Pt(7.5)
        fr_f1.font.italic = True
        fr_f1.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Notice Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)
    c_draft = b_tbl.rows[0].cells[0]
    set_cell_shading(c_draft, "FCE4D6")
    set_cell_margins(c_draft, top=25, bottom=25, left=80, right=80)
    p_d = c_draft.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = RED_RGB

    c_hdr = b_tbl.rows[1].cells[0]
    set_cell_shading(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=42, bottom=42, left=85, right=85)
    p_h = c_hdr.paragraphs[0]
    p_h.paragraph_format.space_after = Pt(0)
    rh1 = p_h.add_run("INITIATING COVERAGE  |  ")
    rh1.font.name = "Calibri"
    rh1.font.size = Pt(11.0)
    rh1.font.bold = True
    rh1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rh2 = p_h.add_run("TAKE-TWO INTERACTIVE SOFTWARE, INC. (NASDAQ: TTWO)  |  Nov 30, 2026")
    rh2.font.name = "Calibri"
    rh2.font.size = Pt(10.5)
    rh2.font.bold = True
    rh2.font.color.rgb = WHITE_RGB
    for r in b_tbl.rows:
        r.cells[0].width = Inches(7.2)

    # Top Two-Column Block: Left = Rating & Key Data Box; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(3.05)
    right_c.width = Inches(4.15)
    set_cell_shading(left_c, LIGHT_GREY_HEX)
    set_cell_margins(left_c, top=40, bottom=40, left=65, right=65)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=15)

    kv_lines = [
        ("Rating:", "HOLD (Initiating Coverage)", True, NAVY_RGB),
        ("Price (2026-11-27 Close):", "$230.22", True, DARK_RGB),
        ("12-Month Price Target:", "$212.00 (-7.9%)", True, RED_RGB),
        ("52-Week Trading Range:", "$183.86 – $265.94", False, DARK_RGB),
        ("Diluted Shares (TSM):", "192.0M", False, DARK_RGB),
        ("Market Cap (Diluted):", "$44,202.2M ($44.2B)", False, DARK_RGB),
        ("Enterprise Value (EV):", "$45,020.5M ($45.0B)", False, DARK_RGB),
        ("Gross Debt / Cash & STI:", "$2,519.8M / $1,673.6M", False, DARK_RGB),
        ("WACC / Base Terminal g:", "9.42% / 3.00%", False, DARK_RGB),
        ("Bear / Base / Bull Range:", "$108.25 / $212.14 / $329.04", False, DARK_RGB),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False, MUTED_RGB),
        ("Status / Fiscal Year-End:", "DRAFT | FY Ends March 31", False, MUTED_RGB),
    ]
    for idx, (k, v, is_b, col_rgb) in enumerate(kv_lines):
        p = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.4)
        rk = p.add_run(k + " ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.bold = True
        rk.font.color.rgb = DARK_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.2 if is_b else 7.9)
        rv.font.bold = is_b
        rv.font.color.rgb = col_rgb

    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_after = Pt(1)
    rpr = rp0.add_run("Figure 1 - TTWO 24M Price Performance vs. S&P 500")
    rpr.font.name = "Calibri"
    rpr.font.size = Pt(8.0)
    rpr.font.bold = True
    rpr.font.color.rgb = NAVY_RGB
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_after = Pt(0)
    rprs = rp2.add_run("Source: Yahoo Finance (through 2026-11-27); internal draft 12M Target ($212.00).")
    rprs.font.name = "Calibri"
    rprs.font.size = Pt(6.9)
    rprs.font.italic = True
    rprs.font.color.rgb = MUTED_RGB

    # Section Headline Bar
    hbar = doc.add_table(rows=1, cols=1)
    hbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hbar)
    hc = hbar.rows[0].cells[0]
    hc.width = Inches(7.2)
    set_cell_shading(hc, SUBHDR_HEX)
    set_cell_margins(hc, top=28, bottom=28, left=70, right=70)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(0)
    hr_bar = hp1.add_run("INITIATING COVERAGE — HOLD ($212.00 PT) | GTA VI SHATTERS RECORDS ($3.79B DAY 1), BUT VALUATION ALREADY PRICES IN THE SUPERCYCLE")
    hr_bar.font.name = "Calibri"
    hr_bar.font.size = Pt(8.5)
    hr_bar.font.bold = True
    hr_bar.font.color.rgb = NAVY_RGB

    # 4 Dense Quantified Page-1 Bullets
    p1_bullets = [
        "**Initiating at HOLD with a $212.00 12M Target (-7.9% vs. $230.22), Contrarian to Street Euphoria ($285.48 Mean PT).** Following Rockstar Games' November 19, 2026 launch of *Grand Theft Auto VI* (`GTA VI`) — which shattered entertainment history with **$3.79 billion in Day-One retail sales**, **32.5 million pre-release units**, and a **99 Metacritic score** (Form 8-K, Nov 20, 2026) — Take-Two stands as the last independent U.S.-listed AAA publisher after Electronic Arts' $55.0B take-private (Aug 4, 2026). While we project a massive FY2027E guidance beat, our SBC-expensed, non-peak-extrapolated valuation indicates that $45.0B EV already discounts our entire Base Case.",
        "**Stale Pre-Launch Guidance Sets Up a Massive February 2027 Q3 FY27 Beat-and-Raise.** Management's November 9 pre-launch outlook ($8.0B–$8.2B FY27 Net Bookings; $7.98B–$8.18B GAAP revenue) predated *GTA VI*'s record debut. We model **FY2027E Net Bookings of $11,049.9M (+64.4% YoY)** and **GAAP Revenue of $9,549.9M (+43.5%)**, generating a **+$1,500M Deferred Revenue surge** and **$3,675.8M Levered FCF** `[ASSUMPTION]`, followed by a **FY2028E GAAP peak of $11,450.2M** (+19.9%) as deferred revenue unwinds alongside a Holiday 2027 PC port and *GTA VI Online* / FiveM UGC ramp.",
        "**Structural Margin Expansion Meets Honest SBC & Mobile UA Discipline.** Steep roll-off of Zynga acquired intangible amortization ($725.7M FY26A → $65.0M FY31E) plus Zynga Direct-to-Consumer (DTC) web-shop fee savings (30% → ~5%) lift GAAP Gross Margin from **57.2% (FY26A) to 69.5% (FY31E)** `[ASSUMPTION]`. However, keeping **$462M–$485M/yr of SBC strictly expensed**, modeling ongoing Zynga performance UA (~19.5%–21.5% S&M) and Rockstar internal royalties, and normalizing FY29E (-4.4% revenue dip) yields a sustainable **27.6% FY31E GAAP EBIT margin** (`$3,659.3M` GAAP EBITDA; `$2,731.6M` UFCF) rather than peak-cycle extrapolation.",
        "**Valuation & Risk/Reward Skew ($108.25 Bear / $212.14 Base / $329.04 Bull).** At a live **9.42% WACC** (`4.94%` 10Y Treasury), our 50% Perpetuity DCF (`g = 3.00%`, **$201.01/sh**), 25% Exit Multiple DCF (`16.5x` FY31E EBITDA, **$249.22/sh**), and 25% Trading Comps (`15.5x` Blended FY27E–FY28E EBITDA, **$197.31/sh**) blend to **$212.00** (Prob-Weighted EV: **$220.59**; Precedent M&A floor: **$236.33** at 0% weight). We await either a tactical pullback below **~$185/sh** or verified Q4 FY27 *GTA VI Online* KPIs confirming Bull-Case monetization.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, bullet_char="■ ", font_size=8.0, space_after=2.0)

    def _fmt_usd_p1(v: float) -> str:
        return f"(${abs(v):,.1f})" if v < 0 else f"${v:,.1f}"

    def _fmt_eps_p1(v: float) -> str:
        return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"

    def _fmt_gr_p1(v: float) -> str:
        return "0.0%" if abs(v) < 0.0005 else f"{v*100:+.1f}%"

    # Bottom Page-1 Financial & Valuation Summary Table (FY24A - FY29E)
    p1_idx = [1, 2, 3, 5, 6, 7]
    p1_hdrs = ["Financial Summary ($M, except EPS/Mult)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E"]
    ev_c = SNAP["dcf"]["current_ev"]
    px_c = SNAP["val_summary"]["price"]
    p1_rows = [
        ["Net Bookings (Operational Cash KPI)"] + [_fmt_usd_p1(SNAP['rev_model']['net_bookings'][i]) for i in p1_idx],
        ["Total GAAP Net Revenue"] + [_fmt_usd_p1(SNAP['is']['revenue'][i]) for i in p1_idx],
        ["GAAP Revenue YoY Growth (%)"] + [_fmt_gr_p1(SNAP['is']['rev_growth'][i]) for i in p1_idx],
        ["GAAP Gross Margin (%)"] + [f"{SNAP['is']['gross_margin'][i]*100:.1f}%" for i in p1_idx],
        ["GAAP-Basis EBITDA (SBC Expensed)"] + [_fmt_usd_p1(SNAP['is']['ebitda'][i]) for i in p1_idx],
        ["GAAP-Basis EBITDA Margin (%)"] + [f"{SNAP['is']['ebitda_margin'][i]*100:.1f}%" for i in p1_idx],
        ["GAAP Diluted EPS ($)"] + [_fmt_eps_p1(SNAP['is']['diluted_eps'][i]) for i in p1_idx],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [_fmt_usd_p1(SNAP['cf']['fcf'][i]) for i in p1_idx],
        ["EV / GAAP Revenue (x)"] + [f"{ev_c/SNAP['is']['revenue'][i]:.1f}x" for i in p1_idx],
        ["EV / GAAP-Basis EBITDA (x)"] + [f"{ev_c/SNAP['is']['ebitda'][i]:.1f}x" if SNAP['is']['ebitda'][i] > 0 else "NM" for i in p1_idx],
        ["GAAP P/E (x)"] + [f"{px_c/SNAP['is']['diluted_eps'][i]:.1f}x" if SNAP['is']['diluted_eps'][i] > 0 else "NM" for i in p1_idx],
    ]
    add_styled_table(
        doc,
        p1_hdrs,
        p1_rows,
        col_widths=[2.58, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77],
        bold_rows={0, 1, 4, 6, 7},
        font_size=7.0,
        source="Take-Two FY25/FY26 Form 10-K (A = Actual); FY27E-FY29E internal draft model [ASSUMPTION] (E = Estimate); GAAP basis with SBC strictly expensed.",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(
        doc,
        "*(Note: Page numbers update automatically upon opening in Microsoft Word or LibreOffice PDF export.)*",
        font_size=8.5,
    )

    toc_guide = [
        ["Page 1", "Initiating Coverage Tear Sheet — HOLD ($212.00 12M Price Target)"],
        ["Section 1", "Investment Thesis Pillars, Debate & Key Risks"],
        ["Section 2", "Company 101 — Overview, History, Management, Products, GTM, Industry, Competition & TAM"],
        ["Section 3", "Financial Analysis, Video Game Accounting, Projection Assumptions & Scenarios"],
        ["Section 4", "Valuation Analysis — WACC, DCF, Sensitivities, Global Comps, Precedent M&A & Football Field"],
        ["Appendix A", "GAAP vs. Non-GAAP & Stock-Based Compensation Reconciliation Notes"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable Links)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft Sign-Off)"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], toc_guide, col_widths=[1.4, 5.8], font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & DEBATE
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Key Debate")
    add_body(
        doc,
        "We initiate coverage of Take-Two Interactive Software, Inc. (NASDAQ: TTWO) with a **HOLD** rating and a **12-month Price Target of $212.00** (-7.9% vs. November 27, 2026 close of $230.22). Our stance reflects a sharp distinction between an **extraordinary operating inflection** — anchored by *Grand Theft Auto VI*'s record-shattering November 19, 2026 launch ($3.79 billion Day-One retail sales, 32.5 million pre-release units, 99 Metacritic per Form 8-K filed November 20, 2026) — and an **already demanding equity valuation ($45.0B EV)** once institutional rigor is applied to Stock-Based Compensation, mobile user acquisition costs, post-launch cycle normalization, and a 4.94% 10-Year U.S. Treasury yield.",
    )
    add_h2(doc, "Four Core Investment Pillars")
    pillars = [
        "**Pillar 1 — Imminent Q3 FY2027 Beat-and-Raise on Stale Pre-Launch Guidance:** Management's November 9, 2026 FY2027 Net Bookings guidance ($8.0B–$8.2B) implied only ~$1.9B–$2.0B of incremental H2 FY27 *GTA VI* Net Bookings. With Day-One retail sales already hitting $3.79B (~$2.65B Net Bookings on Day 1 alone after ~30% platform/retail cuts), our Base Case projects **$11,049.9M FY2027E Net Bookings** (+$2.95B above guidance midpoint) and **$3,675.8M Levered FCF** `[ASSUMPTION]`, virtually guaranteeing a headline-grabbing upward guidance revision in February 2027.",
        "**Pillar 2 — Multi-Year Structural GAAP Earnings & Gross Margin Inflection:** Beyond the *GTA VI* console launch and anticipated Holiday 2027 PC port, Take-Two benefits from two structural profit drivers: (a) Zynga Direct-to-Consumer (DTC) web-shops cutting mobile payment fees from 30% to ~5% (+2,500 bps margin on shifted bookings), and (b) rapid roll-off of Zynga acquired intangible amortization ($725.7M in FY26A declining to $65.0M by FY31E). Together, GAAP Gross Margin expands +1,230 bps from **57.2% (FY26A) to 69.5% (FY31E)**, driving GAAP Diluted EPS from **-$1.62 (FY26A) to $11.66 (FY28E) and $15.50 (FY31E)** `[ASSUMPTION]`.",
        "**Pillar 3 — Unrivaled IP Scarcity After Electronic Arts' $55B Take-Private:** Following Microsoft's $68.7B Activision Blizzard buyout (2023) and the August 4, 2026 completion of EA's $55.0B take-private by PIF, Silver Lake, and Affinity Partners, Take-Two is the sole U.S.-listed pure-play AAA publisher of scale — supported by a Precedent M&A takeover floor of **$203.81–$262.34/share** (base **$236.33/sh**, 0% target weight) and PIF's existing 6.10% equity stake (DEF 14A).",
        "**Pillar 4 — Valuation Discipline Prevents Chasing at $230.22:** Unlike Street consensus ($285.48 mean target, 29 analysts) that values TTWO on SBC-adjusted peak launch multiples, our model strictly expenses **$462M–$485M/yr of SBC**, preserves realistic Zynga UA spend (19.5%–21.5% S&M) and Rockstar internal royalties, normalizes FY29E revenue (-4.4%), and discounts at live **9.42% WACC**. This produces a **$201.01/sh Perpetuity DCF**, **$249.22/sh Exit Multiple DCF**, and **$197.31/sh Trading Comps** — converging at **$212.00 (HOLD)**.",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, bullet_char="■ ")

    add_h2(doc, "What Would Change Our View? (Upgrade vs. Downgrade Triggers)")
    add_bullet(doc, "**Upgrade to BUY Triggers:** (1) Share price pullback below **~$185/share** (>+15% upside to $212 target); (2) Q4 FY27 / FY28 *GTA VI Online* + FiveM creator economy KPIs proving sustainable **$3.0B+/yr** RCS run-rate (shifting toward our **$329.04 Bull Case**); or (3) 10-Year Treasury yields retreating below 4.25% (`WACC < 8.75%`).")
    add_bullet(doc, "**Downgrade to SELL Triggers:** (1) *GTA VI Online* retention or monetization backlash pulling FY28E RCS below 72%; (2) continued Zynga mobile revenue deterioration (>10% YoY contraction following H1 FY27's -8.0% drop); or (3) euphoric post-earnings rally above **$250+/share** without higher steady-state FY29E–FY31E cash flow visibility.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company 101 — Business, Management, Products, Industry & Risks")
    res_md = (REPORTS_DIR / "TTWO_Research_Document_2026-11-30.md").read_text(encoding="utf-8")
    # Extract body starting from "## 1. Company Overview" up to "## 10. Data Sources"
    start_idx = res_md.find("## 1. Company Overview")
    end_idx = res_md.find("## 10. Data Sources")
    body_md = res_md[start_idx:end_idx] if start_idx != -1 and end_idx != -1 else res_md

    # Split at strategic sub-sections to embed Task 4 Company/Industry charts inline!
    parts = body_md.split("\n## ")
    for idx_p, part in enumerate(parts):
        chunk = part if idx_p == 0 else "## " + part
        # Re-prefix section numbers as 2.1, 2.2, ... so heading hierarchy stays clean
        chunk = re.sub(r"^## (\d+)\.\s+", r"### 2.\1 ", chunk)
        render_markdown_section(doc, chunk)
        if chunk.startswith("### 2.4 "):
            add_chart(doc, "chart_05_rcs_vs_full_game_mix.png", "Figure 5 - Recurrent Consumer Spending (RCS) vs. Full Game Mix (FY2023A-FY2031E)", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E draft model [ASSUMPTION].")
        elif chunk.startswith("### 2.5 "):
            add_chart(doc, "chart_06_digital_vs_physical_shift.png", "Figure 6 - Structural Shift to Digital Distribution (FY2023A-FY2031E)", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E draft model [ASSUMPTION].")
        elif chunk.startswith("### 2.8 "):
            add_chart(doc, "chart_15_global_gaming_tam_evolution.png", "Figure 15 - Global Interactive Entertainment TAM Evolution by Platform (CY2024-CY2031E)", "Industry benchmarks (Newzoo Global Games Market Reports) & internal estimates [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenario Modeling")

    add_h2(doc, "3.1 Historical Financial Performance & Video Game Accounting Bridge")
    add_body(
        doc,
        "Take-Two's FY2023A–FY2026A GAAP financial statements require careful analytical normalization. While GAAP net revenue expanded from **$5,349.9M in FY2023A to $6,656.4M in FY2026A** (+18.2% YoY in FY26A; Net Bookings +19.0% to **$6,721.0M**), headline GAAP net losses totaled **-$1,124.7M (FY23A), -$3,744.2M (FY24A), -$4,478.9M (FY25A), and -$298.2M (FY26A)**. Those losses were overwhelmingly non-cash: Take-Two absorbed **$5,887.3M in Zynga goodwill impairments** ($2,342.1M FY24A, $3,545.2M FY25A) and **$4,573.9M in acquired intangible amortization/impairment** across FY23A–FY26A, while simultaneously funding **$2,403.9M in capitalized software development cash outflows** (primarily building *GTA VI*, lifting the capitalized software asset to **$2,577.3M** at September 30, 2026). Stripping out goodwill write-downs and purchase-accounting amortization, **GAAP-Basis EBITDA (with SBC strictly expensed)** rebounded sharply to **$787.9M (11.8% margin)** in FY2026A, generating **$624.3M CFO** and **$461.5M Levered FCF** prior to *GTA VI*.",
    )
    add_chart(doc, "chart_02_revenue_and_net_bookings_growth.png", "Figure 2 - GAAP Net Revenue vs. Operational Net Bookings & Growth (FY2023A-FY2031E)", "Take-Two FY24-FY26 Form 10-K; FY27E-FY31E internal draft projections [ASSUMPTION].")

    add_h2(doc, "3.2 Revenue Model & Multi-Year *GTA VI* Hit-Cycle Assumptions [ASSUMPTION]")
    add_body(
        doc,
        "Our Base Case 5-year revenue model (`FY2027E–FY2031E`) mirrors Take-Two's exact SEC ASC 606/280 disaggregation across Platform (Mobile, Console, PC & Other), Content (RCS vs. Full Game), Channel (Digital vs. Physical), and Geography (United States vs. International), while tracking the **Net Bookings vs. GAAP Revenue Deferred Revenue Bridge**:",
    )
    add_bullet(doc, "**Console (FY26A $2,597.3M → FY27E $5,402.4M → FY28E $6,212.7M → FY31E $6,084.6M):** Driven by ~72M FY2027E *GTA VI* console units (~$4.7B incremental Net Bookings) following $3.79B Day-One retail demand. In FY2028E, console GAAP revenue peaks as FY27 deferred revenue unwinds and *GTA VI Online* scales. Crucially, we model a realistic **-12.0% console normalization in FY2029E** (`$5,467.2M`) so terminal cash flow NEVER extrapolates peak launch sales, before steady +5.5% annual growth in FY30E–FY31E (`NBA 2K`, `WWE 2K`, `BioShock`, `Judas`, and durable *GTA VI Online* live-ops) `[ASSUMPTION]`.")
    add_bullet(doc, "**PC and Other (FY26A $726.1M → FY27E $747.9M → FY28E $1,667.8M → FY31E $1,921.3M):** Modest +3.0% growth in FY27E (console-only *GTA VI* launch), followed by a **+123.0% surge in FY2028E** anchored by our projected Holiday 2027 *GTA VI* PC release (~25M–30M PC units) and FiveM creator/roleplay ecosystem monetization `[ASSUMPTION]`.")
    add_bullet(doc, "**Mobile / Zynga (FY26A $3,333.0M → FY27E $3,399.7M → FY31E $4,191.9M):** Conservative +2.0% FY27E recovery (reflecting H1 FY27's -8.0% softness offset by H2 *Match Factory!* / *Color Block Jam* scaling), accelerating to +5.0%–5.5% annually across FY28E–FY31E as *Top Goal*, *CSR 3*, and DTC web-shop retention mature `[ASSUMPTION]`.")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - GAAP Net Revenue by Platform (Stacked Area, FY2023A-FY2031E)", "Take-Two FY25-FY26 Form 10-K Note 2; FY27E-FY31E internal draft projections [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - GAAP Net Revenue by Geography (Stacked Bar, FY2023A-FY2031E)", "Take-Two FY25-FY26 Form 10-K Note 19; FY27E-FY31E internal draft projections [ASSUMPTION].")
    add_chart(doc, "chart_07_deferred_revenue_cycle.png", "Figure 7 - Cash vs. GAAP Accounting: Deferred Revenue Surge & Unwind Cycle", "Take-Two FY24-FY26 Form 10-K BS; FY27E-FY31E internal draft projections [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY24A-FY31E, 8 cols)
    is_idx = [1, 2, 3, 5, 6, 7, 8, 9]
    is_hdrs = ["Income Statement ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Net Bookings (Cash KPI)"] + [f"{SNAP['rev_model']['net_bookings'][i]:,.1f}" for i in is_idx],
        ["Total GAAP Net Revenue"] + [f"{SNAP['is']['revenue'][i]:,.1f}" for i in is_idx],
        ["  YoY Revenue Growth (%)"] + [f"{SNAP['is']['rev_growth'][i]*100:+.1f}%" for i in is_idx],
        ["Total Cost of Revenue"] + [f"{SNAP['is']['cogs'][i]:,.1f}" for i in is_idx],
        ["GAAP Gross Profit"] + [f"{SNAP['is']['gross_profit'][i]:,.1f}" for i in is_idx],
        ["  Gross Margin (%)"] + [f"{SNAP['is']['gross_margin'][i]*100:.1f}%" for i in is_idx],
        ["Selling & Marketing (incl. UA/SBC)"] + [f"{SNAP['is']['sm'][i]:,.1f}" for i in is_idx],
        ["Research & Development (incl. SBC)"] + [f"{SNAP['is']['rd'][i]:,.1f}" for i in is_idx],
        ["General & Administrative (incl. SBC)"] + [f"{SNAP['is']['ga'][i]:,.1f}" for i in is_idx],
        ["D&A (OpEx) + Reorg + GW Impair."] + [f"{(SNAP['is']['da_opex'][i]+SNAP['is']['gw_imp'][i]+SNAP['is']['reorg'][i]):,.1f}" for i in is_idx],
        ["GAAP Operating Income (EBIT)"] + [f"{SNAP['is']['ebit'][i]:,.1f}" for i in is_idx],
        ["  GAAP EBIT Margin (%)"] + [f"{SNAP['is']['ebit_margin'][i]*100:.1f}%" for i in is_idx],
        ["Interest & Other, net"] + [f"{SNAP['is']['int_net'][i]:,.1f}" for i in is_idx],
        ["Income Tax Provision / (Benefit)"] + [f"{SNAP['is']['tax'][i]:,.1f}" for i in is_idx],
        ["GAAP Net Income / (Loss)"] + [f"{SNAP['is']['net_income'][i]:,.1f}" for i in is_idx],
        ["GAAP Diluted EPS ($)"] + [f"${SNAP['is']['diluted_eps'][i]:.2f}" for i in is_idx],
        ["GAAP-Basis EBITDA (SBC Exp.)"] + [f"{SNAP['is']['ebitda'][i]:,.1f}" for i in is_idx],
        ["  GAAP-Basis EBITDA Margin (%)"] + [f"{SNAP['is']['ebitda_margin'][i]*100:.1f}%" for i in is_idx],
        ["Memo: Stock-Based Comp (Expensed)"] + [f"{SNAP['is']['sbc'][i]:,.1f}" for i in is_idx],
    ]
    add_styled_table(
        doc,
        is_hdrs,
        is_rows,
        col_widths=[2.08, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64],
        bold_rows={0, 1, 4, 10, 14, 15, 16},
        highlight_rows={10, 16},
        font_size=7.0,
        caption="Table 1 - Take-Two Interactive Consolidated Income Statement (FY2024A-FY2031E, Base Case)",
        source="Take-Two FY25/FY26 Form 10-K; FY27E-FY31E internal draft model [ASSUMPTION].",
    )

    add_h2(doc, "3.3 Margin Bridge, Capitalized Software Cycle & OpEx Leverage")
    add_body(
        doc,
        "Three operating mechanics govern Take-Two's margin trajectory from FY2026A to FY2031E: (1) **Capitalized Software Amortization Surge & Normalization** — software development amortization in COGS jumps from **$439.8M (FY26A) to $1,146.0M (FY27E)** as *GTA VI*'s ~$2.0B+ development pool begins amortizing upon launch, before moderating to **$762M–$793M/yr** in FY29E–FY31E (broadly matching ongoing annual cash software investment of $790M–$830M); (2) **Acquired Intangibles Roll-Off** — total acquired intangible amortization falls from **$725.7M (FY26A) and $623.0M (FY27E guidance) to $65.0M (FY31E)**, contributing +1,000 bps to GAAP Gross Margin; and (3) **Realistic OpEx Floor** — while *GTA VI* drives strong fixed-cost leverage, we explicitly retain **19.5% S&M** (due to Zynga mobile UA), **12.0% R&D** (9,998 dev FTEs + SBC), and **8.5% G&A** in FY31E, yielding a highly defensible **27.6% FY31E GAAP EBIT margin** (`30.0%` GAAP EBITDA margin) `[ASSUMPTION]`.",
    )
    add_chart(doc, "chart_08_capitalized_software_cycle.png", "Figure 8 - Capitalized Software Development Balance, Cash Spend & COGS Amortization", "Take-Two FY24-FY26 Form 10-K Note 7 & CF; FY27E-FY31E draft model [ASSUMPTION].")
    add_chart(doc, "chart_09_acquired_intangibles_rolloff.png", "Figure 9 - Acquired Intangibles Roll-Off Driving Structural GAAP Gross Margin Expansion", "Take-Two FY25-FY26 Form 10-K Note 8; FY27E-FY31E draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_gross_and_ebit_margins.png", "Figure 10 - Margin Transformation: Gross, GAAP-Basis EBITDA & GAAP EBIT Margins", "Take-Two FY25-FY26 Form 10-K; FY27E-FY31E draft model (SBC expensed) [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_leverage_profile.png", "Figure 11 - Operating Expense Leverage Profile (% of GAAP Revenue, FY23A-FY31E)", "Take-Two FY25-FY26 Form 10-K; FY27E-FY31E draft model [ASSUMPTION].")

    add_h2(doc, "3.4 Cash Flow Inflection, Deleveraging & Capital Allocation")
    add_body(
        doc,
        "Cash generation leads GAAP profitability dramatically during the *GTA VI* launch. In **FY2027E**, **Cash from Operations surges to $3,966.2M** (vs. $624.3M in FY26A), powered by $818.4M GAAP Net Income, $1,944.0M non-cash D&A/intangibles/software amortization, $462.0M SBC, and **+$1,500.0M Deferred Revenue cash inflow**, net of -$720.0M cash software investment `[ASSUMPTION]`. After -$290.3M CapEx (matching Q2 FY27 guidance of ~$290M), **FY2027E Levered Free Cash Flow reaches $3,675.8M** (`38.5%` of GAAP revenue). Across FY2027E–FY2031E, cumulative Levered FCF totals **$15.69 billion** — enabling full cash retirement of **$1,730M of maturing debt** ($30M 2026 Convertibles, $600M 2027 Notes, $800M 2028 Notes, $300M 2029 Notes), **$2.95 billion in cumulative share repurchases** (FY28E–FY31E via the existing 10.0M-share authorization), and a swing from **$846.2M Net Debt (Q2 FY27)** to **$12.46 billion Net Cash by FY2031E** `[ASSUMPTION]`.",
    )

    cf_bs_rows = [
        ["Cash from Operations (CFO)"] + [f"{SNAP['cf']['cfo'][i]:,.1f}" for i in is_idx],
        ["  of which: Cash Cap SW Dev"] + [f"{SNAP['cf']['sw_cap'][i]:,.1f}" for i in is_idx],
        ["  of which: Change in Def. Rev."] + [f"{SNAP['cf']['d_defrev'][i]:,.1f}" for i in is_idx],
        ["Capital Expenditures (Fixed Assets)"] + [f"{SNAP['cf']['capex'][i]:,.1f}" for i in is_idx],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [f"{SNAP['cf']['fcf'][i]:,.1f}" for i in is_idx],
        ["Debt Repayment (Scheduled)"] + [f"{SNAP['cf']['debt_rep'][i]:,.1f}" for i in is_idx],
        ["Share Repurchases (Treasury Stock)"] + [f"{SNAP['cf']['buyback'][i]:,.1f}" for i in is_idx],
        ["Ending Cash & ST Investments"] + [f"{SNAP['bs']['cash_sti'][i]:,.1f}" for i in is_idx],
        ["Total Gross Debt (Carrying)"] + [f"{SNAP['bs']['tot_debt'][i]:,.1f}" for i in is_idx],
        ["Net Debt / (Net Cash)"] + [f"{SNAP['bs']['net_debt'][i]:,.1f}" for i in is_idx],
        ["Capitalized Software Dev Asset (BS)"] + [f"{SNAP['bs']['sw_tot'][i]:,.1f}" for i in is_idx],
        ["Current Deferred Revenue (BS)"] + [f"{SNAP['bs']['def_rev'][i]:,.1f}" for i in is_idx],
        ["Total Stockholders' Equity"] + [f"{SNAP['bs']['tot_eq'][i]:,.1f}" for i in is_idx],
        ["Balance Sheet Check (= 0.00)"] + [f"{SNAP['bs']['bs_check'][i]:.2f}" for i in is_idx],
    ]
    add_styled_table(
        doc,
        ["Cash Flow & Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
        cf_bs_rows,
        col_widths=[2.08, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64, 0.64],
        bold_rows={0, 4, 7, 9, 12, 13},
        highlight_rows={4, 9},
        font_size=7.0,
        caption="Table 2 - Cash Flow Statement & Balance Sheet Summary (FY2024A-FY2031E, Base Case)",
        source="Take-Two FY24-FY26 Form 10-K; FY27E-FY31E internal draft model [ASSUMPTION]; Balance Check = 0.00 every period.",
    )
    add_chart(doc, "chart_12_fcf_and_cash_conversion.png", "Figure 12 - Cash Flow Inflection: CFO, CapEx & Levered FCF (FY2023A-FY2031E)", "Take-Two FY25-FY26 Form 10-K; FY27E-FY31E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_deleveraging.png", "Figure 13 - Balance Sheet Fortress: Deleveraging to $12.5B Net Cash by FY2031E", "Take-Two FY24-FY26 Form 10-K; FY27E-FY31E scheduled debt retirement [ASSUMPTION].")
    add_chart(doc, "chart_16_debt_maturity_tower.png", "Figure 16 - Debt Maturity Tower vs. Current Liquidity ($2,529.8M Total Principal)", "Take-Two Q2 FY2027 Form 10-Q Note 10 & FY2026 Form 10-K Note 11 (Sept 30, 2026).")

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis (`Scenarios!Case` Switch)")
    add_body(
        doc,
        "Our workbook features a single live `Case` selector (`1=Bear, 2=Base, 3=Bull`) driving all financial statements and DCF outputs with zero balance-sheet breaks (`0.00` across all 3 scenarios). **Bear Case (20% prob., $108.25/sh):** Assumes *GTA VI Online* retention disappoints, Zynga mobile stagnates (~1.5%–2.5% growth) with elevated UA (21.8% S&M), and FY31E GAAP EBIT margin stalls at 18.9% (`g = 2.00%`, `13.5x` exit). **Base Case (55% prob., $212.14/sh):** Models ~72M FY27E console units, Holiday 2027 PC launch, ~$2.5B steady-state *GTA VI Online* RCS, 35% Zynga DTC mix, and normalized 27.6% FY31E GAAP EBIT margin (`g = 3.00%`, `16.5x` exit). **Bull Case (25% prob., $329.04/sh):** Models a *GTA VI Online* + FiveM UGC supercycle ($3.5B+/yr RCS), 50% mobile DTC shift, and 35.3% FY31E GAAP EBIT margin (`g = 3.25%`, `18.5x` exit) `[ASSUMPTION]`.",
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebitda.png", "Figure 14 - Bear / Base / Bull Scenario Operating & Valuation Comparison", "Audited 3-case workbook toggle (`Scenarios!Case = 1, 2, 3`) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Valuation Analysis & Investment Recommendation")

    # Integrate structured Task 3 valuation content cleanly with exact Excel tables & charts
    add_h2(doc, "4.1 Gross-Capitalization WACC Build (9.42%)")
    wacc_d = SNAP["wacc"]
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, 2026-11-27)", f"{wacc_d['rf']*100:.2f}%", "Yahoo Finance ^TNX close (4.936%)"],
        ["Blume-Adjusted 5Y Monthly Equity Beta", f"{wacc_d['beta']:.2f}x", "0.67 x 0.918 raw + 0.33 x 1.00 [ASSUMPTION]"],
        ["U.S. Equity Risk Premium (ERP)", f"{wacc_d['erp']*100:.2f}%", "Institutional US implied ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Ke = Rf + Beta x ERP)", f"{wacc_d['ke']*100:.2f}%", "Large-cap NASDAQ-100 issuer (0 bps size prem.)"],
        ["Pre-Tax Cost of Debt (Market YTM)", f"{wacc_d['kd_pre']*100:.2f}%", "10Y UST + ~116 bps BBB-/Baa3 spread [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate", f"{wacc_d['tax_marg']*100:.1f}%", "21% US Federal + 3% blended state [ASSUMPTION]"],
        ["After-Tax Cost of Debt [Kd x (1 - t)]", f"{wacc_d['kd_at']*100:.2f}%", "Tax-shielded debt cost"],
        ["Equity Weight (E / [E + D + P])", f"{wacc_d['eq_wt']*100:.2f}%", f"Diluted Market Cap ${wacc_d['eq_val']:,.1f}M"],
        ["Debt Weight (D / [E + D + P])", f"{wacc_d['debt_wt']*100:.2f}%", f"Gross Debt ${wacc_d['debt_val']:,.1f}M (excl. ASC 842 leases)"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_d['wacc']*100:.2f}%", "Single source linked to DCF!C20"],
    ]
    add_styled_table(
        doc,
        ["WACC Component", "Value", "Source / Methodology"],
        wacc_rows,
        col_widths=[3.1, 1.1, 3.0],
        bold_rows={3, 6, 9},
        highlight_rows={9},
        font_size=8.0,
        caption="Table 3 - Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="Audited TTWO_Financial_Model_2026-11-30.xlsx (WACC tab); Yahoo Finance & Q2 FY27 Form 10-Q.",
    )

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis")
    add_body(
        doc,
        "Explicit FY2027E–FY2031E UFCFs are discounted on a **mid-year convention (`t - 0.5`: 0.5 to 4.5)** at `WACC = 9.42%`, yielding a cumulative **PV of Explicit UFCFs of `$10,169.8M`**. Under our **Primary Perpetuity Growth Method (`g = 3.00%`, discounted mid-year at `4.5`)**, undiscounted Terminal Value is `$43,842.9M` (`PV = $29,242.2M`, representing **`74.2%` of EV** — explicitly disclosed above the 50%–70% mature-company benchmark due to Take-Two's multi-decade IP tail rather than tuning WACC or `g`), yielding **Implied EV of `$39,411.9M`**, **Implied Equity Value of `$38,593.6M`**, and **`$201.01/share` (`-12.7%`)** (implying a conservative `12.0x` FY31E Exit EV/EBITDA). Cross-checking via our **Exit Multiple Method (`16.5x` FY31E GAAP EBITDA of `$3,659.3M`, strictly discounted EOY at `N = 5.0`)** yields **Implied EV of `$48,669.2M`** and **`$249.22/share` (`+8.3%`)** (implying a `4.68%` perpetuity growth rate).",
    )

    dcf_d = SNAP["dcf"]
    dcf_rows = [
        ["Sum of PV of Explicit UFCFs (FY27E-FY31E)", f"${dcf_d['sum_pv_ufcf']:,.1f}", f"${dcf_d['sum_pv_ufcf']:,.1f}"],
        ["Terminal Parameter (g / Exit EV/EBITDA)", f"{dcf_d['tg']*100:.2f}%", f"{dcf_d['exit_mult']:.1f}x"],
        ["Undiscounted Terminal Value ($M)", f"${dcf_d['tv_perp']:,.1f}", f"${dcf_d['tv_exit']:,.1f}"],
        ["Present Value of Terminal Value ($M)", f"${dcf_d['pv_tv_perp']:,.1f}", f"${dcf_d['pv_tv_exit']:,.1f}"],
        ["Implied Enterprise Value ($M)", f"${dcf_d['ev_perp']:,.1f}", f"${dcf_d['ev_exit']:,.1f}"],
        ["  Diagnostic: TV % of Enterprise Value", f"{dcf_d['tv_pct_ev']*100:.1f}%", f"{dcf_d['pv_tv_exit']/dcf_d['ev_exit']*100:.1f}%"],
        ["Less: Total Gross Debt (Q2 FY27 Carrying)", f"(${dcf_d['gross_debt']:,.1f})", f"(${dcf_d['gross_debt']:,.1f})"],
        ["Plus: Unrestricted Cash, STI & Equity Inv.", f"${dcf_d['cash_sti']+dcf_d['eq_inv']:,.1f}", f"${dcf_d['cash_sti']+dcf_d['eq_inv']:,.1f}"],
        ["Implied Equity Value ($M)", f"${dcf_d['eq_perp']:,.1f}", f"${dcf_d['eq_exit']:,.1f}"],
        ["Fully Diluted Shares (TSM, M)", f"{dcf_d['diluted_shares']:.1f}", f"{dcf_d['diluted_shares']:.1f}"],
        ["Implied Share Price ($/share)", f"${dcf_d['px_perp']:.2f}", f"${dcf_d['px_exit']:.2f}"],
        ["Implied Return vs. $230.22 (%)", f"{(dcf_d['px_perp']/dcf_d['price']-1)*100:+.1f}%", f"{(dcf_d['px_exit']/dcf_d['price']-1)*100:+.1f}%"],
    ]
    add_styled_table(
        doc,
        ["DCF Valuation Bridge ($M, except per-share)", "Perpetuity Method (Primary)", "Exit Multiple (Cross-Check)"],
        dcf_rows,
        col_widths=[3.6, 1.8, 1.8],
        bold_rows={4, 8, 10, 11},
        highlight_rows={10},
        font_size=8.0,
        caption="Table 4 - DCF Enterprise-to-Equity Valuation Bridge (Base Case, SBC Strictly Expensed)",
        source="Audited TTWO_Financial_Model_2026-11-30.xlsx (DCF tab); Mid-year perp (t=4.5), strict EOY exit (t=5.0).",
    )
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 29 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($201.01/share)", "Audited TTWO_Financial_Model_2026-11-30.xlsx (DCF tab; 192.0M diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 28 - DCF 5x5 Sensitivity Analysis: WACC vs. Terminal Growth Rate ($/share)", "Audited TTWO_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT 5x5 grid).", width_in=5.4)

    add_h2(doc, "4.3 Comparable Company Analysis & Precedent M&A Cross-Check")
    add_body(
        doc,
        "We benchmark Take-Two against 8 publicly traded global gaming peers (USD-converted as of November 27, 2026; Electronic Arts excluded following its August 4, 2026 $55B take-private). Global peers trade at a median of **3.0x LTM EV/Revenue** and **10.3x LTM EV/EBITDA**, while pure-play AAA console IP leaders command steep scarcity multiples (**Capcom 16.3x EV/EBITDA / 7.1x EV/Rev**; **Nintendo 19.0x EV/EBITDA / 3.9x EV/Rev**) vs. mobile peer **Playtika at 4.1x EV/EBITDA**. Applying a balanced **13.5x – 15.5x – 17.5x** multiple to Take-Two's Blended FY2027E–FY2028E Average GAAP-Basis EBITDA (`$2,496.9M`) yields **$171.30 – $197.31 – $223.32/share**. Separately, our 5-deal **Precedent M&A cross-check** (anchored by EA at $55.0B / 20.0x EBITDA and Activision Blizzard at $68.7B / 21.8x EBITDA; median **18.5x EV/EBITDA**) implies a **$203.81 – $236.33 – $262.34/share** takeover floor, assigned **0% weight** in our standalone 12-month Price Target.",
    )

    comp_rows = []
    for p in SNAP["comps"]["peers"]:
        eb_m = f"{p['ebitda_margin']*100:.1f}%" if isinstance(p["ebitda_margin"], (int, float)) else "NM"
        ev_r = f"{p['ev_rev']:.1f}x" if isinstance(p["ev_rev"], (int, float)) else "NM"
        ev_e = f"{p['ev_ebitda']:.1f}x" if isinstance(p["ev_ebitda"], (int, float)) else "NM"
        comp_rows.append([
            f"{p['name']} ({p['ticker']})",
            f"${p['mcap']:,.0f}",
            f"${p['ev']:,.0f}",
            f"${p['rev']:,.0f}",
            f"{p['rev_growth']*100:+.1f}%",
            f"{p['gross_margin']*100:.1f}%",
            eb_m,
            ev_r,
            ev_e,
        ])
    for stat_lbl in ["Maximum", "75th Percentile", "Median (Peer Group)", "25th Percentile", "Minimum"]:
        st = SNAP["comps"]["stats"][stat_lbl]
        comp_rows.append([
            stat_lbl, "—", "—", "—",
            f"{st['rev_growth']*100:+.1f}%",
            f"{st['gross_margin']*100:.1f}%",
            f"{st['ebitda_margin']*100:.1f}%",
            f"{st['ev_rev']:.1f}x",
            f"{st['ev_ebitda']:.1f}x",
        ])
    # Add TTWO FY28E Target row
    comp_rows.append([
        "Take-Two Interactive (TTWO — FY28E)",
        f"${SNAP['dcf']['mcap']:,.0f}",
        f"${SNAP['dcf']['current_ev']:,.0f}",
        f"${SNAP['is']['revenue'][6]:,.0f}",
        f"{SNAP['is']['rev_growth'][6]*100:+.1f}%",
        f"{SNAP['is']['gross_margin'][6]*100:.1f}%",
        f"{SNAP['is']['ebitda_margin'][6]*100:.1f}%",
        f"{SNAP['dcf']['current_ev']/SNAP['is']['revenue'][6]:.1f}x",
        f"{SNAP['dcf']['current_ev']/SNAP['is']['ebitda'][6]:.1f}x",
    ])
    add_styled_table(
        doc,
        ["Company (Ticker)", "MCap ($M)", "EV ($M)", "Rev ($M)", "Rev Gr", "GM %", "EBITDA %", "EV/Rev", "EV/EBITDA"],
        comp_rows,
        col_widths=[1.92, 0.72, 0.72, 0.68, 0.62, 0.58, 0.66, 0.62, 0.68],
        bold_rows={8, 9, 10, 11, 12, 13},
        highlight_rows={10, 13},
        font_size=6.8,
        caption="Table 5 - Global Interactive Entertainment Comparable Companies (USD Millions, as of Nov 27, 2026)",
        source="Yahoo Finance (2026-11-27, USD-converted at spot FX); TTWO FY28E internal draft model [ASSUMPTION].",
    )
    add_chart(doc, "chart_30_comps_ev_ebitda_vs_margin.png", "Figure 30 - Global Gaming Peer Valuation Multiples (EV/EBITDA & EV/Revenue)", "Yahoo Finance USD-adjusted peer data (2026-11-27); RBLX & UBI.PA excluded from EV/EBITDA (negative EBITDA).")

    add_h2(doc, "4.4 Valuation Summary, Football Field & Probability-Weighted Cross-Check")
    ff_trows = []
    for row_ff in SNAP["val_summary"]["football_field"]:
        ff_trows.append([
            row_ff["method"],
            f"${row_ff['low']:.2f}",
            f"${row_ff['base']:.2f}",
            f"${row_ff['high']:.2f}",
            f"{row_ff['weight']*100:.0f}%",
            f"${row_ff['weighted_base']:.2f}",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)"],
        ff_trows,
        col_widths=[3.10, 0.80, 0.80, 0.80, 0.70, 1.00],
        bold_rows={6},
        highlight_rows={6},
        font_size=7.8,
        caption="Table 6 - Blended 12-Month Price Target Reconciliation ($212.14 Unrounded -> $212.00 Rounded | HOLD)",
        source="Audited TTWO_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Current price $230.22 (2026-11-27).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 32 - Take-Two Interactive (TTWO) Valuation Football Field", "Audited TTWO_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Current $230.22 vs. 12M Target $212.00.")

    sc_trows = []
    for sc in SNAP["val_summary"]["scenarios"]:
        sc_trows.append([
            sc["name"],
            f"{sc['prob']*100:.0f}%",
            f"{sc['cagr']*100:.1f}%",
            f"{sc['ebit_m31']*100:.1f}%",
            f"${sc['perp']:.2f}",
            f"${sc['exit']:.2f}",
            f"${sc['blended']:.2f}",
            f"${sc['contrib']:.2f}",
        ])
    sc_trows.append(["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", f"${SNAP['val_summary']['prob_wt_value']:.2f}", f"${SNAP['val_summary']['prob_wt_value']:.2f}"])
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "Rev CAGR", "FY31 EBIT%", "DCF Perp", "DCF Exit", "Blended", "Wt. Contrib."],
        sc_trows,
        col_widths=[1.80, 0.58, 0.78, 0.82, 0.78, 0.78, 0.82, 0.84],
        bold_rows={1, 3},
        highlight_rows={3},
        font_size=7.6,
        caption="Table 7 - Bear / Base / Bull Probability-Weighted Scenario Cross-Check ($220.59 Expected Value)",
        source="Audited 3-case workbook toggle (`Scenarios!Case = 1, 2, 3`); exact SUMPRODUCT verification.",
    )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A — GAAP vs. Non-GAAP & SBC Accounting Reconciliation")
    add_body(
        doc,
        "Per institutional research integrity guardrails, GAAP and Non-GAAP metrics are explicitly separated throughout this report. Take-Two's management reports **Non-GAAP EBITDA** (defined in Q2 FY2027 Form 8-K Exhibit 99.1 as GAAP Net Income excluding interest, taxes, depreciation, and amortization/impairment of acquired intangibles — notably keeping recurring software development amortization inside Cost of Revenue) alongside management adjustment columns for Deferred Revenue and Stock-Based Compensation ($462M FY27E guidance). In our model and DCF valuation, **GAAP-Basis EBITDA keeps SBC strictly expensed**, and **Unlevered Free Cash Flow (UFCF) never adds back SBC**. Adding back SBC in FY2027E–FY2031E would artificially inflate apparent EBITDA by $460M–$485M/yr (+400 bps margin) and mask ~2.5% annual equity dilution.",
    )

    add_h1(doc, "Appendix B — Data Sources & Primary Filing References")
    sources = [
        ("Take-Two Form 8-K (Ex. 99.1 — GTA VI $3.79B Day-One Sales, filed Nov 20, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026075217/exhibit9918k.htm"),
        ("Take-Two Form 10-Q (Q2 FY2027 ended Sept 30, 2026, filed Nov 9, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026072254/ttwo-20260930.htm"),
        ("Take-Two Form 8-K (Q2 FY2027 Earnings Release & FY27 Guidance, filed Nov 9, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026072175/ttwo2q27earningsrelease.htm"),
        ("Take-Two Form 8-K (Microsoft Xbox Publisher License Agreement, filed Sept 30, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026064001/ttwo-20260928.htm"),
        ("Take-Two Form DEF 14A (2026 Proxy Statement, filed July 27, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026049813/ttwo-20260727.htm"),
        ("Take-Two Form 10-K (FY2026 Annual Report ended Mar 31, 2026, filed May 22, 2026)", "https://www.sec.gov/Archives/edgar/data/946581/000162828026037434/ttwo-20260331.htm"),
        ("Take-Two Form 10-K (FY2025 Annual Report ended Mar 31, 2025, filed May 20, 2025)", "https://www.sec.gov/Archives/edgar/data/946581/000162828025026694/ttwo-20250331.htm"),
        ("Take-Two Form 10-K (FY2024 Annual Report ended Mar 31, 2024, filed May 22, 2024)", "https://www.sec.gov/Archives/edgar/data/946581/000162828024024623/ttwo-20240331.htm"),
        ("Electronic Arts Press Release (Completion of $55B Take-Private, Aug 4, 2026)", "https://www.ea.com/en/news/ea-announces-completion-of-acquisition"),
        ("SEC EDGAR Company Filings Portal — Take-Two Interactive (CIK 0000946581)", "https://www.sec.gov/edgar/browse/?CIK=0000946581"),
    ]
    for idx_s, (stxt, surl) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2.5)
        r_num = p.add_run(f"{idx_s}. ")
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(9.0)
        add_hyperlink(p, stxt, surl)
    add_body(doc, "11. Market Prices, Treasury Yields (`^TNX`), and Global Peer Financials: Yahoo Finance API (`yfinance`), accessed November 30, 2026 (market close November 27, 2026).", font_size=9.0)

    add_h1(doc, "Appendix C — Disclosures & Important Disclaimers")
    add_body(
        doc,
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research initiation draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be published, distributed externally, or relied upon for trading decisions without independent human verification.",
        font_size=8.8,
    )
    add_body(
        doc,
        "**Not Investment Advice:** This draft report is prepared solely for internal institutional research workflow evaluation and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results. Investing in public equities involves risk of principal loss.",
        font_size=8.8,
    )
    add_body(
        doc,
        "**Data Sources, Assumptions & Rating System:** All historical financial figures are extracted directly from Take-Two Interactive Software, Inc.'s primary SEC EDGAR filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified deterministically against live SEC XBRL data. Forward projections, operating drivers, WACC parameters, and target multiples represent illustrative analyst draft assumptions (`[ASSUMPTION]`) subject to analyst review. Standardized 12-month expected total return rating scale: **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), **SELL** (`<= -10.0%`).",
        font_size=8.8,
    )
    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "PENDING"],
        ["Draft Generation Date", "November 30, 2026 (Market Close: November 27, 2026)", "DRAFT ONLY"],
    ]
    add_styled_table(doc, ["Review Stage", "Reviewer / Details", "Status"], sign_rows, col_widths=[2.0, 3.8, 1.4], font_size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved initiation report DOCX to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
