#!/usr/bin/env python3
"""
Mondelez International, Inc. (NASDAQ: MDLZ) — Task 5 Institutional DOCX Report Assembler
Programmatically assembles:
  research/companies/MDLZ/reports/MDLZ_Initiation_Report_2026-11-30.docx

Reads directly from:
  - research/companies/MDLZ/models/MDLZ_Financial_Model_2026-11-30.xlsx (data_only=True cached values)
  - research/companies/MDLZ/reports/MDLZ_Research_Document_2026-11-30.md
  - research/companies/MDLZ/reports/MDLZ_Valuation_Analysis_2026-11-30.md
  - research/companies/MDLZ/reports/charts/chart_*.png (all 20 300-DPI PNGs)
  - research/companies/MDLZ/data/model_summary.json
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

ROOT = Path("research/companies/MDLZ")
MODEL_PATH = ROOT / "models/MDLZ_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports/MDLZ_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/MDLZ_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports/charts"
SUMMARY_JSON = ROOT / "data/model_summary.json"
OUT_DOCX = ROOT / "reports/MDLZ_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
HIGHLIGHT_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
GREEN_RGB = RGBColor(0x1B, 0x6B, 0x3A)

fig_counter = 0


def set_cell_bg(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "0563C1")
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_page_number_field(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_inline_formatted(p, text: str, size_pt: float = 9.5, base_color=DARK_RGB, base_bold: bool = False) -> None:
    """Convert inline **bold**, *italic*, and `code` cleanly into Word runs with ZERO raw markdown tokens."""
    # Strip backticks cleanly
    cleaned = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", cleaned)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(size_pt)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.bold = base_bold
            r.font.name = "Calibri"
            r.font.size = Pt(size_pt)
            r.font.color.rgb = base_color
        else:
            r = p.add_run(tok)
            r.bold = base_bold
            r.font.name = "Calibri"
            r.font.size = Pt(size_pt)
            r.font.color.rgb = base_color


def add_sec_heading(doc: Document, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_sub_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.8)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size_pt: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted(p, text, size_pt=size_pt)


def add_bullet_p(doc: Document, text: str, glyph: str = "■ ", size_pt: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rg = p.add_run(glyph)
    rg.font.name = "Calibri"
    rg.font.size = Pt(size_pt)
    rg.font.bold = True
    rg.font.color.rgb = NAVY_RGB
    add_inline_formatted(p, text, size_pt=size_pt)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     right_align_from: int = 1,
                     font_size: float = 8.2,
                     caption: str | None = None,
                     source: str | None = None) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.2)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    hl = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = i in hl
        bg = HIGHLIGHT_HEX if is_hl else (LIGHT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "")
            is_bold = is_hl or (clean_v.startswith("**") and clean_v.endswith("**"))
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.6)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, fname: str, title: str, width_in: float = 5.85) -> None:
    global fig_counter
    fig_counter += 1
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(f"Figure {fig_counter}: {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    p_img.add_run().add_picture(str(CHART_DIR / fname), width=Inches(width_in))


def parse_md_sections(md_path: Path) -> dict[str, str]:
    text = md_path.read_text(encoding="utf-8")
    parts = re.split(r"(?m)^##\s+", text)
    sections = {}
    for p in parts[1:]:
        lines = p.splitlines()
        title = lines[0].strip()
        body = "\n".join(lines[1:]).strip()
        sections[title] = body
    return sections


def render_md_section(doc: Document, md_body: str, skip_tables: bool = False) -> None:
    """Render clean prose, subheadings, bullets, and markdown tables into Word with zero raw markdown."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_sub_heading(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                hl = set()
                for row_str in tbl_lines[2:]:
                    cells = [c.strip() for c in row_str.strip("|").split("|")]
                    if len(cells) == len(headers):
                        if any(k in cells[0] for k in ("Total", "Median", "Blended", "Probability", "Mondelēz")):
                            hl.add(len(rows))
                        rows.append(cells)
                if rows:
                    add_styled_table(doc, headers, rows, highlight_rows=hl, font_size=7.9)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", line), glyph="▸ ")
            i += 1
            continue
        if line.startswith("*Source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, line)
        i += 1


def assemble() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    summary = json.loads(SUMMARY_JSON.read_text())
    base = summary["base"]
    bear = summary["bear"]
    bull = summary["bull"]
    res_secs = parse_md_sections(RES_MD)

    doc = Document()
    # Margins: 0.65" all around -> 7.2" usable width (dense institutional layout)
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("MONDELĒZ INTERNATIONAL, INC. (NASDAQ: MDLZ)  |  INITIATING COVERAGE  |  HOLD  |  PT: $69.00  |  DRAFT")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = MUTED_RGB
        rf2 = ftr.add_run()
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(7.8)
        rf2.font.color.rgb = MUTED_RGB
        add_page_number_field(rf2)

    # =========================================================================
    # PAGE 1: WALL STREET INSTITUTIONAL TEAR SHEET
    # =========================================================================
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(3)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = RED_RGB

    # Masthead Table
    mast = doc.add_table(rows=2, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_cell_bg(mast.cell(0, 0), NAVY_HEX)
    set_cell_bg(mast.cell(0, 1), NAVY_HEX)
    set_cell_margins(mast.cell(0, 0), top=70, bottom=70, left=100, right=80)
    set_cell_margins(mast.cell(0, 1), top=70, bottom=70, left=80, right=100)
    mast.cell(0, 0).width = Inches(4.7)
    mast.cell(0, 1).width = Inches(2.5)

    p00 = mast.cell(0, 0).paragraphs[0]
    p00.paragraph_format.space_after = Pt(1)
    r_ic = p00.add_run("INITIATING COVERAGE  |  GLOBAL CONSUMER STAPLES\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = p00.add_run("Mondelēz International, Inc. (NASDAQ: MDLZ)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(16.5); r_co.font.bold = True; r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    p01 = mast.cell(0, 1).paragraphs[0]
    p01.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p01.paragraph_format.space_after = Pt(1)
    r_rt = p01.add_run("RATING: HOLD\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_pt = p01.add_run("12M Target Price: $69.00 (+1.8%)\nTotal Return: +4.9% (incl. 3.07% yield)")
    r_pt.font.name = "Calibri"; r_pt.font.size = Pt(8.8); r_pt.font.bold = True; r_pt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    set_cell_bg(mast.cell(1, 0), SUBHDR_HEX)
    set_cell_bg(mast.cell(1, 1), SUBHDR_HEX)
    set_cell_margins(mast.cell(1, 0), top=35, bottom=35, left=100, right=80)
    set_cell_margins(mast.cell(1, 1), top=35, bottom=35, left=80, right=100)
    p10 = mast.cell(1, 0).paragraphs[0]
    r10 = p10.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  Reviewer: [ANALYST NAME — REVIEW REQUIRED]")
    r10.font.name = "Calibri"; r10.font.size = Pt(8.0); r10.font.bold = True; r10.font.color.rgb = NAVY_RGB
    p11 = mast.cell(1, 1).paragraphs[0]
    p11.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r11 = p11.add_run("Close: $67.77  |  52W: $51.20–$68.92")
    r11.font.name = "Calibri"; r11.font.size = Pt(8.2); r11.font.bold = True; r11.font.color.rgb = NAVY_RGB

    # Headline Investment Hook
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(5)
    p_hook.paragraph_format.space_after = Pt(3)
    rhk = p_hook.add_run("Cocoa Inflection Confirmed in Q3 2026, But Recovery Already Capitalized Near 52W High — Initiate at HOLD ($69 PT)")
    rhk.font.name = "Calibri"; rhk.font.size = Pt(11.2); rhk.font.bold = True; rhk.font.color.rgb = NAVY_RGB

    # Key Snapshot KPI Bar (4-col compact grid)
    kpi_rows = [
        ["Current Share Price (2026-11-27)", "$67.77", "Diluted Market Cap (1,273.6M sh)", "$86,314M ($86.3B)"],
        ["12-Month Target Price (Raw $69.32)", "$69.00 (+1.8%)", "Enterprise Value (EV)", "$105,748M ($105.7B)"],
        ["Indicated Dividend / Yield", "$2.08 / 3.07%", "Gross Debt / Net Debt (Q3 26A)", "$21,743M / $20,077M"],
        ["WACC / Terminal g / Exit Mult.", "7.41% / 2.50% / 13.5x", "Scenario Range (Bear / Base / Bull)", "$49.07 / $69.32 / $90.99"],
    ]
    add_styled_table(
        doc,
        ["Market & Valuation Metric", "Value", "Capitalization & Model Metric", "Value"],
        kpi_rows,
        col_widths=[2.1, 1.4, 2.2, 1.5],
        right_align_from=1,
        font_size=7.8,
    )

    # 4 Quantified Executive Bullets
    add_bullet_p(doc, "**Q3 FY2026 Confirms Fundamental Cocoa Inflection:** Organic Net Revenue rose +2.1% on a **+1.8pp positive volume/mix turnaround** (vs. -3.7pp in FY2025), Adjusted Gross Margin jumped **+380 bps YoY to 34.2%**, and Europe Adjusted Operating Income surged **+53.0% YoY** ($459M) as ICE cocoa futures normalized ~50% from peak to **$5,385/MT**.", size_pt=8.7, space_after=2.2)
    add_bullet_p(doc, "**Wide-Moat Emerging-Market & Global Snacking Compounder:** With **91.2% core snacking revenue** (#1 global biscuits, #2 chocolate) and **72.9% international / ~40% emerging-market mix** (Q3 26 AMEA Organic +7.7%, LatAm +6.9%), Mondelēz structurally outgrows U.S. legacy center-store peers and is well-insulated from U.S. GLP-1/MAHA headwinds.", size_pt=8.7, space_after=2.2)
    add_bullet_p(doc, "**Multi-Year Margin & Cash Flow Recovery Modeled:** Base Case models GAAP EBIT margin recovering from its **9.2% FY2025 trough** (13.2% Adj. OI) to **15.3% in FY2027E** and **16.7% by FY2030E**, lifting Levered FCF from **$3.1B in FY2026E** (aligned with ~$3.0B guidance) to **$6.1B by FY2030E** and Adjusted EPS from **$2.99 (FY26E) to $4.91 (FY30E)**.", size_pt=8.7, space_after=2.2)
    add_bullet_p(doc, "**Balanced Risk/Reward Near 52-Week High — HOLD ($69.00 PT):** Trading at **$67.77** (98.3% of 52W High, +32.4% off 52W low; **13.6x FY27E EBITDA / 17.7x FY27E Adj. EPS**), shares already price in FY27–FY28 cocoa normalization. Three independent methodologies tightly converge (**Perp DCF $70.08**, **Exit DCF $69.75**, **Comps $67.37**; blended **$69.32 -> $69.00**). Await a pullback toward **$58–$60** or North America volume acceleration before turning constructive.", size_pt=8.7, space_after=3.0)

    # Figure 1 Stock Chart (sized cleanly for Page 1)
    add_chart(doc, "chart_01_stock_price_performance.png", "MDLZ 5-Year Share Price Performance vs. S&P 500, XLP & Hershey (2021–2026)", width_in=5.55)

    # Page 1 Financial Summary Table (Live from Excel!)
    p1_cols = [4, 5, 6, 8, 9, 10, 12]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY30E
    p1_hdr = ["Financial Summary ($M, except EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    def fmt_row(ws, r, kind="curr"):
        vals = []
        for c in p1_cols:
            v = float(ws.cell(r, c).value or 0)
            if kind == "curr": vals.append(f"${v:,.0f}")
            elif kind == "pct": vals.append(f"{v*100:.1f}%")
            elif kind == "eps": vals.append(f"${v:.2f}")
            elif kind == "mult": vals.append(f"{v:.1f}x")
        return vals

    p1_rows = [
        ["Net Revenues ($M)"] + fmt_row(ws_is, 6, "curr"),
        ["GAAP Gross Margin (%)"] + fmt_row(ws_is, 10, "pct"),
        ["GAAP Operating Income (EBIT, $M)"] + fmt_row(ws_is, 16, "curr"),
        ["GAAP EBITDA (SBC Expensed, $M)"] + fmt_row(ws_is, 38, "curr"),
        ["GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 33, "eps"),
        ["Adjusted Diluted EPS (Non-GAAP, $/sh)"] + fmt_row(ws_is, 44, "eps"),
        ["Levered Free Cash Flow ($M)"] + fmt_row(ws_cf, 22, "curr"),
        ["Net Debt / GAAP EBITDA (x)"] + fmt_row(ws_bs, 50, "mult"),
    ]
    add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.3, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7],
                     highlight_rows={0, 4, 6}, font_size=7.5,
                     source="SEC FY24/FY25 10-Ks, Q3 2026 10-Q; Audited MDLZ Financial Model (FY26E-FY30E [ASSUMPTION]).")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & Q3 FY2026 INFLECTION ANALYSIS
    # =========================================================================
    add_sec_heading(doc, "1. INVESTMENT THESIS & Q3 FY2026 INFLECTION READ-THROUGH", page_break=True)
    add_body_p(doc, "Mondelēz International sits at a pivotal fundamental crossroads entering FY2027. For twenty-four months between late 2023 and late 2025, an unprecedented West African cocoa crop failure drove ICE cocoa futures (CC=F) from ~$2,500/MT to an all-time record above $11,000/MT. Because chocolate accounts for 33.0% of Mondelēz's consolidated revenue ($13.2B LTM), the shock triggered severe double-sided P&L compression in FY2025: physical cocoa inflation compressed Adjusted Operating Margin by 300 bps (16.2% to 13.2%) and dragged Adjusted EPS down 12.8% to $2.92, while -$1,341M of mark-to-market commodity derivative losses crushed GAAP Operating Margin to 9.2% and GAAP Diluted EPS down 44.7% to $1.89.")
    add_body_p(doc, "Q3 FY2026 earnings (filed October 29, 2026) provided the clearest empirical confirmation that the worst of the cocoa cycle has passed. Consolidated Organic Net Revenue grew +2.1% led by a +1.8pp volume/mix rebound (+550 bps sequential improvement versus FY2025's -3.7pp volume decline), Adjusted Gross Margin expanded +380 bps YoY to 34.2%, and Europe Adjusted Operating Income surged +53.0% YoY (+55.3% constant currency) to $459M (+470 bps margin) even as management selectively reinvested -3.7pp in European chocolate pricing to restart +1.6pp regional volume growth. With ICE cocoa futures settling at $5,385/MT as of November 27, 2026 (~50% below peak), lower-cost 2026/2027 cocoa hedges are now rolling sequentially into physical COGS across FY2027–FY2028.")
    add_body_p(doc, "Why HOLD Rather Than BUY? Our disciplined HOLD rating and $69.00 12-month price target (+1.8% price upside; +4.9% total return including the 3.07% dividend yield) reflect valuation discipline rather than franchise skepticism. Having rallied +32.4% off its $51.20 52-week low to $67.77 (98.3% of its $68.92 52-week high), MDLZ already trades at 13.6x our normalized FY2027E GAAP EBITDA ($7,795M) and 17.7x FY2027E Adjusted EPS ($3.84)—a substantial ~25% EV/EBITDA premium to the 8-peer Global Snacking & Packaged Food median (10.9x) and roughly in line with Hershey (13.2x) and PepsiCo (12.4x). Meanwhile, North America (27.1% of sales) remains pressured by U.S. consumer value seeking and promotions (Q3 2026 flat 0.0pp Vol/Mix and -6.4% Adjusted OI), and the 10-year U.S. Treasury yield at 4.94% caps defensive staples multiple expansion. We recommend patience until a pullback toward $58–$60 creates a >=15% margin of safety, or until FY2027 execution validates a Bull Case margin trajectory above 18%.")

    add_chart(doc, "chart_05_cocoa_futures_vs_gross_margin.png", "The Cocoa Cost Cycle: ICE Cocoa Futures (CC=F) vs. MDLZ Gross Margin")
    add_chart(doc, "chart_06_organic_volmix_vs_pricing.png", "Organic Revenue Inflection: +550 bps Vol/Mix Turnaround from FY25 to Q3 26")
    add_chart(doc, "chart_07_segment_operating_margins.png", "Q3 FY2026 Regional Margin & Adjusted Operating Income Inflection")

    # =========================================================================
    # SECTIONS 2–8: VERBATIM TASK 1 COMPANY 101 RESEARCH + EMBEDDED CHARTS
    # =========================================================================
    add_sec_heading(doc, "2. COMPANY OVERVIEW & GLOBAL SEGMENT ARCHITECTURE", page_break=True)
    render_md_section(doc, res_secs.get("1. COMPANY OVERVIEW", ""))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Net Revenues by Product Category — 91%+ Core Snacking Pure-Play (FY22A–FY30E)")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Net Revenues by Geographic Segment & International Mix (FY22A–FY30E)")

    add_sec_heading(doc, "3. COMPANY HISTORY & PORTFOLIO TRANSFORMATION", page_break=True)
    render_md_section(doc, res_secs.get("2. COMPANY HISTORY", ""))

    add_sec_heading(doc, "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE", page_break=True)
    render_md_section(doc, res_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", ""))

    add_sec_heading(doc, "5. PRODUCTS, POWER BRANDS & COCOA DERIVATIVE MECHANICS", page_break=True)
    render_md_section(doc, res_secs.get("4. PRODUCTS & SERVICES (AND THE 2024–2026 COCOA COST CYCLE)", ""))
    add_chart(doc, "chart_08_gaap_vs_adjusted_ebit_bridge.png", "GAAP vs. Adjusted Operating Income & MTM Commodity Derivative Swings")

    add_sec_heading(doc, "6. CUSTOMERS, GO-TO-MARKET & ERP TRANSFORMATION", page_break=True)
    render_md_section(doc, res_secs.get("5. CUSTOMERS & GO-TO-MARKET STRATEGY", ""))

    add_sec_heading(doc, "7. INDUSTRY OVERVIEW & SECULAR STRUCTURAL DEBATES", page_break=True)
    render_md_section(doc, res_secs.get("6. INDUSTRY OVERVIEW", ""))

    add_sec_heading(doc, "8. COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY (TAM / SAM)", page_break=True)
    render_md_section(doc, res_secs.get("7. COMPETITIVE LANDSCAPE", ""))
    add_chart(doc, "chart_17_peer_multiples_comparison.png", "Global Snacking & Packaged Food Trading Multiples Benchmarking")
    add_chart(doc, "chart_18_peer_margins_vs_valuation.png", "Peer Valuation Positioning: Gross Margin vs. EV/EBITDA")
    render_md_section(doc, res_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", ""))

    # =========================================================================
    # SECTION 9: INTEGRATED 3-STATEMENT FINANCIAL MODEL & PROJECTION ASSUMPTIONS
    # =========================================================================
    add_sec_heading(doc, "9. INTEGRATED FINANCIAL MODEL & 5-YEAR PROJECTIONS (FY2022A–FY2030E)", page_break=True)
    add_body_p(doc, "All historical financial statements below reconcile exactly to Mondelēz's audited FY2024/FY2025 Forms 10-K, Q3 FY2026 Form 10-Q, and SEC EDGAR XBRL companyfacts (verified at 67/67 PASS, 0 FAIL). Forward projections (FY2026E–FY2030E, tagged [ASSUMPTION]) are driven by our integrated 9-tab live-formula workbook (1,315 formulas, 0 errors, Balance Sheet check = $0.00 across Bear, Base, and Bull cases). Stock-Based Compensation is strictly expensed inside GAAP SG&A, EBIT, EBITDA, and DCF UFCF.")

    # Full Income Statement Table (FY22A-FY30E excluding LTM to keep 9 clean annual cols)
    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    ann_hdrs = ["Income Statement ($M, except EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    def grab_ann(ws, r, kind="curr"):
        out = []
        for c in ann_cols:
            v = float(ws.cell(r, c).value or 0)
            if kind == "curr": out.append(f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})")
            elif kind == "pct": out.append(f"{v*100:.1f}%")
            elif kind == "eps": out.append(f"${v:.2f}")
            elif kind == "sh": out.append(f"{v:,.0f}")
            elif kind == "mult": out.append(f"{v:.1f}x")
        return out

    is_tbl_rows = [
        ["Net Revenues"] + grab_ann(ws_is, 6, "curr"),
        ["Cost of Sales"] + grab_ann(ws_is, 8, "curr"),
        ["Gross Profit (GAAP)"] + grab_ann(ws_is, 9, "curr"),
        ["  GAAP Gross Margin (%)"] + grab_ann(ws_is, 10, "pct"),
        ["SG&A Expenses (incl. SBC)"] + grab_ann(ws_is, 11, "curr"),
        ["Impairments, Exit & Intang. Amort., Net"] + [f"(${abs(float(ws_is.cell(13,c).value)+float(ws_is.cell(15,c).value)-float(ws_is.cell(14,c).value)):,.0f})" for c in ann_cols],
        ["Operating Income (GAAP EBIT)"] + grab_ann(ws_is, 16, "curr"),
        ["  GAAP EBIT Margin (%)"] + grab_ann(ws_is, 17, "pct"),
        ["Interest & Other / Benefit Plan, Net"] + [f"${(float(ws_is.cell(18,c).value)+float(ws_is.cell(19,c).value)+float(ws_is.cell(20,c).value)):,.0f}" for c in ann_cols],
        ["Earnings Before Income Taxes (EBT)"] + grab_ann(ws_is, 21, "curr"),
        ["Income Tax Provision"] + grab_ann(ws_is, 22, "curr"),
        ["Equity Method Earnings & Tx, Net"] + [f"${(float(ws_is.cell(24,c).value)+float(ws_is.cell(25,c).value)):,.0f}" for c in ann_cols],
        ["Net Earnings Attributable to MDLZ"] + grab_ann(ws_is, 28, "curr"),
        ["Diluted Shares Outstanding (M)"] + grab_ann(ws_is, 31, "sh"),
        ["GAAP Diluted EPS ($/sh)"] + grab_ann(ws_is, 33, "eps"),
        ["Memo: GAAP EBITDA (SBC Exp.)"] + grab_ann(ws_is, 38, "curr"),
        ["Memo: Adjusted Operating Income"] + grab_ann(ws_is, 42, "curr"),
        ["Memo: Adjusted Diluted EPS ($/sh)"] + grab_ann(ws_is, 44, "eps"),
        ["Dividends Declared Per Share ($/sh)"] + grab_ann(ws_is, 34, "eps"),
    ]
    add_styled_table(doc, ann_hdrs, is_tbl_rows, col_widths=[1.8] + [0.6] * 9,
                     highlight_rows={0, 2, 6, 12, 14, 15, 17}, font_size=7.0,
                     caption="Table 1: Consolidated Income Statement & Non-GAAP Memo (FY2022A–FY2030E, Base Case)",
                     source="SEC FY24/FY25 10-Ks, Q3 2026 10-Q; MDLZ_Financial_Model_2026-11-30.xlsx (FY26E-FY30E [ASSUMPTION]).")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Consolidated Net Revenues & YoY Growth Trajectory (FY22A–FY30E)")
    add_chart(doc, "chart_09_profitability_margins_trajectory.png", "Gross, EBITDA & EBIT Margin Recovery Trajectory (FY22A–FY30E)")
    add_chart(doc, "chart_10_eps_gaap_vs_adjusted.png", "GAAP vs. Adjusted Diluted EPS Trajectory (FY22A–FY30E)")

    # Cash Flow Statement Table
    cf_hdrs = ["Cash Flow Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_tbl_rows = [
        ["Consolidated Net Earnings"] + grab_ann(ws_cf, 7, "curr"),
        ["Depreciation & Amortization"] + grab_ann(ws_cf, 8, "curr"),
        ["Stock-Based Compensation"] + grab_ann(ws_cf, 9, "curr"),
        ["Unrealized Deriv. & Non-Cash, Net"] + [f"${(float(ws_cf.cell(10,c).value)+float(ws_cf.cell(11,c).value)):,.0f}" for c in ann_cols],
        ["Changes in Working Capital, Net"] + [f"${sum(float(ws_cf.cell(r,c).value) for r in (12,13,14,15)):,.0f}" for c in ann_cols],
        ["Cash from Operations (CFO)"] + grab_ann(ws_cf, 16, "curr"),
        ["Capital Expenditures"] + grab_ann(ws_cf, 18, "curr"),
        ["Acquisitions, Divestitures & Other CFI"] + [f"${(float(ws_cf.cell(19,c).value)+float(ws_cf.cell(20,c).value)):,.0f}" for c in ann_cols],
        ["Cash from Investing (CFI)"] + grab_ann(ws_cf, 21, "curr"),
        ["Levered Free Cash Flow (CFO - CapEx)"] + grab_ann(ws_cf, 22, "curr"),
        ["  FCF Margin (% of Net Revenues)"] + grab_ann(ws_cf, 23, "pct"),
        ["Net Debt Issuance / (Repayment)"] + grab_ann(ws_cf, 25, "curr"),
        ["Share Repurchases"] + grab_ann(ws_cf, 26, "curr"),
        ["Cash Dividends Paid"] + grab_ann(ws_cf, 27, "curr"),
        ["Cash from Financing (CFF)"] + grab_ann(ws_cf, 29, "curr"),
        ["Ending Cash & Restricted Cash"] + grab_ann(ws_cf, 33, "curr"),
    ]
    add_styled_table(doc, cf_hdrs, cf_tbl_rows, col_widths=[1.8] + [0.6] * 9,
                     highlight_rows={5, 9, 15}, font_size=7.0,
                     caption="Table 2: Consolidated Cash Flow Statement & Free Cash Flow (FY2022A–FY2030E, Base Case)",
                     source="SEC FY24/FY25 10-Ks, Q3 2026 10-Q; MDLZ_Financial_Model_2026-11-30.xlsx (FY26E-FY30E [ASSUMPTION]).")

    add_chart(doc, "chart_11_fcf_and_conversion.png", "Operating Cash Flow, CapEx, Levered FCF & FCF Margin (FY22A–FY30E)")
    add_chart(doc, "chart_12_capital_allocation_returns.png", "Capital Allocation: Dividends, Share Buybacks & CapEx (FY22A–FY30E)")
    add_chart(doc, "chart_13_dividend_growth_and_yield.png", "Dividend Per Share Growth & FCF Payout Ratio Discipline (FY22A–FY30E)")

    # Balance Sheet & Credit Metrics Table
    bs_hdrs = ["Balance Sheet & Credit ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_tbl_rows = [
        ["Cash, Equiv. & Restricted Cash"] + grab_ann(ws_bs, 6, "curr"),
        ["Trade Receivables, Net"] + grab_ann(ws_bs, 7, "curr"),
        ["Inventories, Net"] + grab_ann(ws_bs, 9, "curr"),
        ["Total Current Assets"] + grab_ann(ws_bs, 11, "curr"),
        ["Property, Plant & Equipment, Net"] + grab_ann(ws_bs, 12, "curr"),
        ["Goodwill & Intangibles, Net"] + [f"${(float(ws_bs.cell(14,c).value)+float(ws_bs.cell(15,c).value)):,.0f}" for c in ann_cols],
        ["Equity Method Investments"] + grab_ann(ws_bs, 18, "curr"),
        ["TOTAL ASSETS"] + grab_ann(ws_bs, 20, "curr"),
        ["Short-Term Borrowings & Curr. LTD"] + [f"${(float(ws_bs.cell(22,c).value)+float(ws_bs.cell(23,c).value)):,.0f}" for c in ann_cols],
        ["Accounts Payable"] + grab_ann(ws_bs, 24, "curr"),
        ["Total Current Liabilities"] + grab_ann(ws_bs, 28, "curr"),
        ["Long-Term Debt (incl. Fin. Leases)"] + grab_ann(ws_bs, 29, "curr"),
        ["TOTAL LIABILITIES"] + grab_ann(ws_bs, 35, "curr"),
        ["TOTAL EQUITY (incl. NCI)"] + grab_ann(ws_bs, 43, "curr"),
        ["Balance Check (Assets - L&E)"] + [f"${float(ws_bs.cell(45,c).value):.2f}" for c in ann_cols],
        ["Total Gross Debt (excl. Op. Leases)"] + grab_ann(ws_bs, 48, "curr"),
        ["Net Debt (Gross Debt - Cash)"] + grab_ann(ws_bs, 49, "curr"),
        ["Net Debt / GAAP EBITDA (x)"] + grab_ann(ws_bs, 50, "mult"),
    ]
    add_styled_table(doc, bs_hdrs, bs_tbl_rows, col_widths=[1.8] + [0.6] * 9,
                     highlight_rows={7, 13, 14, 16, 17}, font_size=7.0,
                     caption="Table 3: Consolidated Balance Sheet & Leverage Metrics (FY2022A–FY2030E, Base Case)",
                     source="SEC FY22-FY25 10-Ks, Q3 2026 10-Q; MDLZ_Financial_Model_2026-11-30.xlsx (Balance Check = $0.00 every period).")

    add_chart(doc, "chart_14_debt_leverage_deleveraging.png", "Gross Debt, Net Debt & Net Leverage Trajectory (FY22A–FY30E)")
    add_chart(doc, "chart_15_debt_maturity_wall.png", "Long-Term Debt Maturity Wall & Currency/Coupon Composition (FY25 10-K Note 8)")
    add_chart(doc, "chart_16_working_capital_efficiency.png", "Working Capital Efficiency: Negative Cash Conversion Cycle (~137 DPO)")

    # =========================================================================
    # SECTION 10: VALUATION ANALYSIS, WACC, DCF, COMPS & SCENARIOS
    # =========================================================================
    add_sec_heading(doc, "10. MULTI-METHODOLOGY VALUATION ANALYSIS & SCENARIOS", page_break=True)
    val_secs = parse_md_sections(VAL_MD)
    render_md_section(doc, val_secs.get("1. EXECUTIVE VALUATION SUMMARY", ""))
    render_md_section(doc, val_secs.get("2. CAPITALIZATION, DILUTED SHARES & ENTERPRISE VALUE BRIDGE", ""))
    render_md_section(doc, val_secs.get("4. DISCOUNTED CASH FLOW (DCF) VALUATION", ""))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "DCF Two-Way Sensitivity Heatmap (WACC × Perpetuity Growth g)")
    render_md_section(doc, val_secs.get("5. COMPARABLE COMPANY ANALYSIS", ""))
    render_md_section(doc, val_secs.get("6. VALUATION RECONCILIATION, FOOTBALL FIELD & SCENARIO ANALYSIS", ""))
    add_chart(doc, "chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field & Scenario Bridge")

    # =========================================================================
    # SECTION 11: RISK ASSESSMENT
    # =========================================================================
    add_sec_heading(doc, "11. COMPREHENSIVE RISK ASSESSMENT", page_break=True)
    render_md_section(doc, res_secs.get("9. RISK ASSESSMENT", ""))

    # =========================================================================
    # SECTION 12: CATALYSTS & UPGRADE/DOWNGRADE TRIGGERS
    # =========================================================================
    add_sec_heading(doc, "12. CATALYSTS, UPGRADE/DOWNGRADE TRIGGERS & MONITORING PLAN", page_break=False)
    render_md_section(doc, val_secs.get("7. KEY CATALYSTS & UPSIDE/DOWNSIDE TRIGGERS (NEXT 12 MONTHS)", ""))
    add_sub_heading(doc, "Rating Upgrade & Downgrade Thresholds")
    add_bullet_p(doc, "**Upgrade to BUY Trigger:** Share price pullback to <= $60.00 (>= +15% upside to $69 PT) with fundamental thesis intact, OR FY2027 guidance/execution confirming cocoa settling <$4,500/MT alongside sticky European pricing and North America Vol/Mix returning to >= +1.5%, supporting intrinsic value >= $78–$80.")
    add_bullet_p(doc, "**Downgrade to SELL Trigger:** West African cocoa supply relapse back >$7,500/MT, aggressive European retailer delistings forcing negative organic growth alongside margin compression, or North America Adjusted OI margin falling below 16.0% due to GLP-1 / private-label erosion.")

    # =========================================================================
    # APPENDIX A: DATA SOURCES & CLICKABLE REFERENCES
    # =========================================================================
    add_sec_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILING REFERENCES", page_break=True)
    sources_list = [
        ("SEC Form 10-K — FY2025 Annual Report (filed 2026-02-04)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026005345/mdlz-20251231.htm"),
        ("SEC Form 10-K — FY2024 Annual Report (filed 2025-02-05)", "https://www.sec.gov/Archives/edgar/data/1103982/000110398225000030/mdlz-20241231.htm"),
        ("SEC Form 10-Q — Q3 FY2026 Quarterly Report (filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026068256/mdlz-20260930.htm"),
        ("SEC Form 8-K (Ex. 99.1) — Q3 FY2026 Earnings Release & Non-GAAP Tables (2026-10-29)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026068233/mdlzearningsreleasecontent.htm"),
        ("SEC Form DEF 14A — 2026 Definitive Proxy Statement (filed 2026-04-03)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026023640/mdlz-20260403.htm"),
        ("SEC Form 8-K — Appointment of CFO Amit Banati & COO Luca Zaramella (2026-06-18)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026044384/mdlz-20260615.htm"),
        ("SEC Form 8-K — CFO Make-Whole Award Amendment (filed 2026-11-25)", "https://www.sec.gov/Archives/edgar/data/1103982/000162828026075952/mdlz-20261120.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001103982, pulled 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001103982.json"),
        ("Yahoo Finance Market Data — MDLZ, ^GSPC, XLP, HSY, ^TNX, CC=F & Global Peers (2026-11-27 Close)", "https://finance.yahoo.com/quote/MDLZ"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Inches(0.15)
        r_b = p.add_run("■ ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.font.color.rgb = NAVY_RGB
        r_l = p.add_run(f"{label}: ")
        r_l.font.name = "Calibri"; r_l.font.size = Pt(8.8); r_l.font.bold = True; r_l.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_sec_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS", page_break=False)
    disclaimers = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as a DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has not been approved by a supervisory analyst or research committee and may not be distributed externally, published, or relied upon as personalized investment advice or a solicitation to buy or sell any security.",
        "**Analyst Attribution Placeholder:** Prepared for internal review and sign-off by [ANALYST NAME — REVIEW REQUIRED]. No analyst credentials, registrations, or firm affiliations are asserted.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = 12-month expected price return between -10.0% and +15.0%; Sell = 12-month expected price return <= -10.0%.",
        "**Accounting, Non-GAAP & Forward Assumptions:** All historical GAAP financials are sourced from SEC EDGAR filings for Mondelēz International, Inc. (CIK 0001103982) and verified deterministically against XBRL companyfacts. Non-GAAP metrics (Adjusted Gross Profit, Adjusted Operating Income, Adjusted EPS, Organic Net Revenue) are presented strictly alongside GAAP equivalents and reconciled to primary filings. Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. All FY2026E–FY2030E financial forecasts, scenario parameters, WACC inputs, and peer valuation multiples represent explicit analyst estimates ([ASSUMPTION]) subject to material revision.",
        "**No Position or Conflict Disclosure:** This automated research draft carries no personal holdings, investment banking relationships, or market-making affiliations with Mondelēz International, Inc. or any peer company mentioned herein.",
    ]
    for d_txt in disclaimers:
        add_body_p(doc, d_txt, space_after=4.0, size_pt=8.4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report ({fig_counter} embedded figures): {OUT_DOCX}")


if __name__ == "__main__":
    assemble()
