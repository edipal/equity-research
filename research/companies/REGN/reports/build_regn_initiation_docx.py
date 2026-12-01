#!/usr/bin/env python3
"""
Task 5: Assemble Institutional-Grade Initiating Coverage Report (.docx)
for Regeneron Pharmaceuticals, Inc. (NASDAQ: REGN).

Reads directly from:
  - research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/REGN/reports/REGN_Research_Document_2026-11-30.md
  - research/companies/REGN/reports/REGN_Valuation_Analysis_2026-11-30.md
  - research/companies/REGN/reports/charts/chart_*.png

Output:
  - research/companies/REGN/reports/REGN_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = REPO_ROOT / "research/companies/REGN/reports/REGN_Research_Document_2026-11-30.md"
VAL_MD_PATH = REPO_ROOT / "research/companies/REGN/reports/REGN_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = REPO_ROOT / "research/companies/REGN/reports/charts"
OUT_DOCX = REPO_ROOT / "research/companies/REGN/reports/REGN_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
DARK_HEX = "172538"
LTBLUE_HEX = "D9E1F2"
MEDBLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
WARN_BG = "FFF2CC"
WARN_BORDER = "BF9000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x17, 0x25, 0x38)
TEAL_RGB = RGBColor(0x1D, 0x6F, 0x42)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
BLACK_RGB = RGBColor(0x11, 0x11, 0x11)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def prevent_row_split(row, is_header: bool = False):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))
    if is_header:
        trPr.append(OxmlElement("w:tblHeader"))


def strip_md_inline(text: str) -> str:
    """Fallback clean stripper if needed."""
    text = re.sub(r"`([^`]*)`", r"\1", text)
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    text = re.sub(r"\*([^*]+)\*", r"\1", text)
    return text


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=BLACK_RGB, base_italic: bool = False):
    """Parse **bold**, *italic*, and `code` tokens cleanly into Word runs with ZERO raw markdown syntax."""
    # Remove backticks around numbers/tickers cleanly first
    text = re.sub(r"`([^`]*)`", r"\1", text)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = p.add_run(part[2:-2])
            run.bold = True
            run.italic = base_italic
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            run = p.add_run(part[1:-1])
            run.italic = True
        else:
            run = p.add_run(part)
            run.italic = base_italic
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_sub_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB
    return p


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc: Document, text: str, glyph: str = "▪", font_size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    r_g = p.add_run(f"{glyph} ")
    r_g.font.name = "Calibri"
    r_g.font.size = Pt(font_size)
    r_g.font.bold = True
    r_g.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    footnote: str | None = None,
):
    right_align_cols = right_align_cols or set(range(1, len(headers)))
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    prevent_row_split(hdr_row, is_header=True)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(strip_md_inline(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row, is_header=False)
        is_b = i in bold_rows
        is_hl = i in highlight_rows
        bg = MEDBLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            clean_v = strip_md_inline(str(val))
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or is_hl
            r.font.color.rgb = DARK_RGB if (is_b or is_hl) else BLACK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(6)
        rf = pf.add_run(strip_md_inline(footnote))
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.5)
        rf.font.italic = True
        rf.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc: Document, filename: str, fig_num: int, caption: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    rc = p_cap.add_run(f"Figure {fig_num}: {caption}")
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.2)
    rc.font.bold = True
    rc.font.italic = True
    rc.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into level-2 sections keyed by heading title."""
    sections: dict[str, list[str]] = {}
    cur = "_PREAMBLE"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str], fig_counter: list[int], inject_charts: dict[str, tuple[str, str]] | None = None):
    """Render markdown lines cleanly into Word prose, bullets, subheadings, and tables (zero raw tokens)."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_sub_heading(doc, strip_md_inline(ln[4:].strip()))
            i += 1
            continue
        if ln.startswith("#### "):
            add_sub_heading(doc, strip_md_inline(ln[5:].strip()))
            i += 1
            continue
        if ln.startswith("> "):
            # Callout box
            quote_txt = ln[2:].strip()
            tbl = doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.rows[0].cells[0]
            set_cell_shading(cell, WARN_BG)
            set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, quote_txt, font_size=8.8, base_color=DARK_RGB)
            doc.add_paragraph().paragraph_format.space_after = Pt(3)
            i += 1
            continue
        if ln.startswith("|"):
            # Parse full markdown table
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                data_rows = []
                bold_r = set()
                hl_r = set()
                for row_l in tbl_lines[2:]:
                    cells = [c.strip() for c in row_l.strip("|").split("|")]
                    while len(cells) < len(hdrs):
                        cells.append("")
                    cells = cells[:len(hdrs)]
                    idx_r = len(data_rows)
                    if any(c.startswith("**") for c in cells):
                        bold_r.add(idx_r)
                    if any(k in strip_md_inline(cells[0]).upper() for k in ("TOTAL", "BLENDED", "PROBABILITY-WEIGHTED", "MEDIAN", "REGENERON", "HEADLINE")):
                        hl_r.add(idx_r)
                    data_rows.append(cells)
                fsize = 7.2 if len(hdrs) >= 8 else 8.0
                add_styled_table(doc, hdrs, data_rows, bold_rows=bold_r, highlight_rows=hl_r, font_size=fsize)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_p(doc, txt, glyph="▪")
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            # Italic source/note line
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(5)
            add_rich_runs(p, ln[1:-1], font_size=8.0, base_color=GREY_RGB, base_italic=True)
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln)
        i += 1


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page setup (0.7" margins for dense institutional equity research layout -> ~7.1" usable width)
    for sec in doc.sections:
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.68)
        sec.right_margin = Inches(0.68)
        sec.different_first_page_header_footer = True

        # Running header on pages 2+
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Regeneron Pharmaceuticals (NASDAQ: REGN) — Initiating Coverage  |  November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Running footer on pages 2+
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("DRAFT — NOT INVESTMENT ADVICE | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Market Data as of 2026-11-27")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.italic = True
        fr.font.color.rgb = GREY_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = BLACK_RGB

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # ==========================================================================
    # 1. Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, WARN_BG)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.2)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # 2. Masthead Block (Navy Banner)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    c_left.width, c_right.width = Inches(4.8), Inches(2.3)
    for c in (c_left, c_right):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=75, bottom=75, left=100, right=100)
    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  LARGE-CAP BIOTECHNOLOGY\n")
    rl1.font.name, rl1.font.size, rl1.font.bold, rl1.font.color.rgb = "Calibri", Pt(8.5), True, RGBColor(0x9D, 0xC3, 0xE6)
    rl2 = pl.add_run("Regeneron Pharmaceuticals, Inc. (NASDAQ: REGN)\n")
    rl2.font.name, rl2.font.size, rl2.font.bold, rl2.font.color.rgb = "Calibri", Pt(14.5), True, WHITE_RGB
    rl3 = pl.add_run("Post-Development-Balance Inflection & Sanofi Next-Gen Bridge Unlock Asymmetric Upside")
    rl3.font.name, rl3.font.size, rl3.font.italic, rl3.font.color.rgb = "Calibri", Pt(9.2), True, RGBColor(0xE8, 0xEE, 0xF5)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.font.name, rr1.font.size, rr1.font.bold, rr1.font.color.rgb = "Calibri", Pt(14), True, RGBColor(0x8E, 0xE4, 0xAF)
    rr2 = pr.add_run(f"12M Price Target: ${ws_val['B15'].value:,.2f}\n")
    rr2.font.name, rr2.font.size, rr2.font.bold, rr2.font.color.rgb = "Calibri", Pt(11), True, WHITE_RGB
    rr3 = pr.add_run(f"Current Price (11/27/26): ${ws_val['B7'].value:,.2f}\nImplied Upside: {ws_val['B16'].value*100:+.1f}% (+29.4% TR)\nReport Date: November 30, 2026")
    rr3.font.name, rr3.font.size, rr3.font.color.rgb = "Calibri", Pt(8.2), RGBColor(0xD9, 0xE1, 0xF2)

    # 3. Key Market & Valuation Strip (Compact 2-row summary grid)
    k_tbl = doc.add_table(rows=2, cols=6)
    k_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(k_tbl)
    k_hdrs = ["52-Week Range", "Diluted Mkt Cap", "Current EV", "Net Cash + Eq. Inv.", "WACC / Term. g", "Bear / Base / Bull"]
    k_vals = [
        "$591.52 – $992.57",
        f"${ws_dcf['C12'].value/1000:,.2f}B (106.13M sh)",
        f"${ws_dcf['C18'].value/1000:,.2f}B",
        f"${(ws_dcf['C16'].value+ws_dcf['C17'].value-ws_dcf['C13'].value)/1000:,.2f}B ($159.86/sh)",
        f"{ws_dcf['C21'].value*100:.2f}% / {ws_dcf['C22'].value*100:.2f}%",
        "$895 / $1,280 / $1,800",
    ]
    for j in range(6):
        c0 = k_tbl.rows[0].cells[j]
        c1 = k_tbl.rows[1].cells[j]
        set_cell_shading(c0, LTBLUE_HEX)
        set_cell_shading(c1, "FFFFFF")
        set_cell_margins(c0, top=30, bottom=30, left=45, right=45)
        set_cell_margins(c1, top=35, bottom=35, left=45, right=45)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k_hdrs[j])
        r0.font.name, r0.font.size, r0.font.bold, r0.font.color.rgb = "Calibri", Pt(7.6), True, NAVY_RGB
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(k_vals[j])
        r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = "Calibri", Pt(8.0), True, DARK_RGB

    # 4. Executive Summary Bullets (4 quantified ■ bullets — crisp Tear Sheet density)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(4)
    p_th.paragraph_format.space_after = Pt(1.5)
    r_th = p_th.add_run("INVESTMENT THESIS HIGHLIGHTS")
    r_th.font.name, r_th.font.size, r_th.font.bold, r_th.font.color.rgb = "Calibri", Pt(9.0), True, NAVY_RGB

    tear_bullets = [
        "**Initiate at BUY — $1,280.00 12M Target (+29.0% Upside; +29.4% TR):** REGN trades at 12.9x FY27E GAAP P/E ($76.92 EPS; $1.06B SBC expensed) and 9.4x FY27E EV/EBITDA ($88.3B EV) vs. peer medians of 17.4x / 16.2x. Blended target ($1,277.56 raw; 50% Perp DCF $1,268, 25% Exit DCF $1,348, 25% Comps) aligns with $1,307 prob.-weighted value (~3.2:1 bull/bear).",
        "**Sanofi Development Balance Paid Off — Structural Margin Inflection:** Full payoff on June 30, 2026 permanently removed ~$930M/yr ($929.7M FY25A) of revenue drag. Q3 2026 Sanofi Collab. Rev. surged +68.5% YoY to $2.72B (37.9% profit share), lifting total revenue +36.3% YoY ($5.12B) and GAAP EBIT margin to 40.0% (vs. 24.9% FY25A).",
        "**Dupixent 2031 LOE Priced In & De-Risked by Oct 2026 $1.0B Sanofi Expansion:** Dupixent hit a $26.2B Q3 run rate (+35% YoY on COPD/CSU/AFRS); Oct 2026 expansion adds 4 next-gen long-acting Type 2 mAbs ($1.0B Q4 upfront, $7.0B milestones, 50/50 global split). Every cell in our 5×5 WACC × g grid exceeds $992.14.",
        "**$16.97B Net Cash & Investments Fortress + U.S. Retina Floor:** Cash & Marketable Securities ($18.86B, incl. $9.56B Noncurrent Marketable often missed by terminals) + $0.81B equity inv. - $2.71B Gross Debt = $159.86/sh (~16% of Mkt Cap). EYLEA HD (+62% YoY to $699M) stabilized U.S. retina (-1.1% YoY) as Libtayo hit $2.2B run rate (+51%).",
    ]
    for b in tear_bullets:
        pb = add_bullet_p(doc, b, glyph="■", font_size=8.0)
        pb.paragraph_format.space_after = Pt(1.8)
        pb.paragraph_format.line_spacing = 1.04

    # 5. Figure 1 on Tear Sheet (sized cleanly for 1-page fit)
    p_img1 = doc.add_paragraph()
    p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img1.paragraph_format.space_before = Pt(3)
    p_img1.paragraph_format.space_after = Pt(1)
    p_img1.paragraph_format.keep_with_next = True
    p_img1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_1y.png"), width=Inches(4.35))
    p_cap1 = doc.add_paragraph()
    p_cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap1.paragraph_format.space_before = Pt(0)
    p_cap1.paragraph_format.space_after = Pt(3)
    rc1 = p_cap1.add_run("Figure 1: REGN 1-Year Share Price & Volume vs. $1,280.00 12-Month Target (Market Close 2026-11-27)")
    rc1.font.name, rc1.font.size, rc1.font.bold, rc1.font.italic, rc1.font.color.rgb = "Calibri", Pt(7.6), True, True, GREY_RGB

    # 6. Page 1 Compact Financial Summary Table (Live from Excel!)
    cols_s = [2, 3, 4, 6, 7, 8, 9, 10]
    hdr_s = ["Financial Summary ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    def fmt_row(ws, row, is_eps=False, is_pct=False):
        vals = []
        for c in cols_s:
            v = float(ws.cell(row, c).value or 0.0)
            if is_eps:
                vals.append(f"${v:,.2f}")
            elif is_pct:
                vals.append(f"{v*100:.1f}%")
            else:
                vals.append(f"${v:,.1f}")
        return vals

    tear_fin_rows = [
        ["Total Revenue"] + fmt_row(ws_is, 7),
        ["YoY Growth %", "—"] + [f"{float(ws_is.cell(8, c).value)*100:+.1f}%" for c in cols_s[1:]],
        ["GAAP EBIT"] + fmt_row(ws_is, 20),
        ["GAAP EBIT Margin %"] + fmt_row(ws_is, 21, is_pct=True),
        ["GAAP EBITDA"] + fmt_row(ws_is, 37),
        ["GAAP Net Income"] + fmt_row(ws_is, 29),
        ["GAAP Diluted EPS"] + fmt_row(ws_is, 34, is_eps=True),
        ["Levered FCF"] + fmt_row(ws_cf, 36),
        ["Net Cash (End)"] + fmt_row(ws_bs, 41),
    ]
    tbl_p1 = add_styled_table(
        doc, hdr_s, tear_fin_rows,
        col_widths=[1.46, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        bold_rows={0, 2, 5, 6, 7}, highlight_rows={0, 6}, font_size=7.0,
        footnote="Source: FY25 10-K (2026-02-04), Q3 26 10-Q/8-K (2026-10-30), REGN_Financial_Model_2026-11-30.xlsx (Base [ASSUMPTION]). FY26E incl. $1.0B Sanofi upfront; SBC expensed."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=20, bottom=20, left=42, right=42)

    doc.add_page_break()
    fig_counter = [2]  # Figure 1 already placed on Page 1

    # ==========================================================================
    # SECTION 1: INVESTMENT SUMMARY & KEY ANALYTICAL DEBATES
    # ==========================================================================
    add_section_heading(doc, "1. Executive Investment Thesis & Key Market Debates")
    add_body_p(doc,
        "We initiate coverage of **Regeneron Pharmaceuticals, Inc. (NASDAQ: REGN)** with a **BUY** rating and a **12-month Price Target of $1,280.00** (+29.0% price appreciation from the November 27, 2026 close of $992.14, plus a 0.38% / $3.76 annual dividend yield for +29.4% total return). Although REGN has rebounded +67.7% from its 52-week low ($591.52) on the strength of three consecutive double-digit growth quarters in 2026, our bottom-up 3-statement and DCF analysis demonstrates that the market has **not yet fully priced** Regeneron's permanent post-Development-Balance earnings power, its $16.97 billion balance sheet cash and strategic investment fortress, or the long-term franchise extension embedded in the October 2026 Sanofi four-antibody collaboration amendment.")
    add_body_p(doc,
        "Our core thesis rests on four quantifiable market debates where our analysis diverges constructively from consensus (which currently carries a flat $993.74 mean target across 26 sell-side analysts):")
    add_bullet_p(doc,
        "**Debate 1 — Is Q3 2026's 40.0% GAAP Operating Margin Sustainable?** Bears argue FY2026E profitability is distorted by the one-time $1.0B Q4 2026 Sanofi upfront payment. Our model strips that upfront out completely in FY2027E and still shows **41.2% GAAP EBIT margin ($8,735.2M EBIT; $9,408.3M GAAP EBITDA; $76.92 GAAP Diluted EPS)**—because extinguishing the $929.7M/yr Sanofi Development Balance permanently lifted Regeneron's net profit capture on Dupixent+Kevzara from 29% (FY2025A) to ~38.5% (FY2027E–FY2030E).")
    add_bullet_p(doc,
        "**Debate 2 — How Steep Is the 2031 Dupixent Patent Cliff?** Dupixent's March 2031 U.S. / 2033 EU LOE is real and represents Regeneron's #1 risk (~58% of FY2030E GAAP revenue via Sanofi). Rather than ignoring LOE, we model it directly via a conservative **2.00% perpetuity terminal growth rate** (implying just 10.5x FY30E exit EV/EBITDA—a 35% discount to peer median 16.2x) and a **25% LOE discount** on FY27E trading multiples. Simultaneously, the October 2026 Sanofi expansion (REGN20423 long-acting IL-13 + three additional next-gen Type 2 antibodies + Phase 2/3 lunsekimig opt-in at a 50/50 global profit split) provides a credible multi-billion-dollar bridge.")
    add_bullet_p(doc,
        "**Debate 3 — Has U.S. EYLEA Found a Floor Against Vabysmo and Biosimilars?** Legacy EYLEA 2 mg (-41% YoY in Q3 2026) faces relentless erosion from Amgen's Pavblu, Biocon's Yesafili, and Roche's Vabysmo. However, EYLEA HD surged +62.3% YoY to $698.8M in Q3 2026 (63.6% of total U.S. EYLEA sales), narrowing total U.S. franchise decline to just -1.1% YoY ($1,098.5M). With FDA approvals for RVO and 20-week dosing already in hand and a U.S. pre-filled syringe (PFS) decision pending, we project total U.S. EYLEA stabilizing at $4.08B–$4.15B through FY2030E.")
    add_bullet_p(doc,
        "**Debate 4 — Does the Market Properly Credit Regeneron's Balance Sheet?** Standard data aggregators report REGN's cash as ~$9.30B (Cash $3.66B + Current Marketable Securities $5.64B), omitting **$9.56B of Noncurrent Marketable Securities** (investment-grade bonds maturing in 1–5 years + $180.5M public equities) and **$814.6M of private/fund strategic equity investments** in Other Noncurrent Assets. Crediting all $19.67B of cash and non-operating investments less $2.71B of Gross Debt lowers true Enterprise Value to **$88.33B** (9.4x FY27E EBITDA) and provides a $159.86/share cash cushion that caps Bear Case downside at -9.8% ($895).")

    add_chart(doc, "chart_02_relative_performance_1y.png", fig_counter[0],
              "1-Year Indexed Price Performance: REGN vs. IBB Biotech ETF & S&P 500 (Base = 100)", width_in=5.8)
    fig_counter[0] += 1
    add_chart(doc, "chart_14_q3_2026_inflection.png", fig_counter[0],
              "Q3 2026 vs. Q3 2025 Inflection: First Full Quarter Post-Sanofi Development Balance Payoff", width_in=5.8)
    fig_counter[0] += 1

    # ==========================================================================
    # SECTIONS 2-10: COMPANY 101 RESEARCH (VERBATIM FROM TASK 1 + EMBEDDED CHARTS)
    # ==========================================================================
    res_sections = parse_md_sections(RES_MD_PATH.read_text())
    section_map = [
        ("1. COMPANY OVERVIEW", "2. Company Overview & Business Model", None),
        ("2. COMPANY HISTORY", "3. Company History & Strategic Evolution", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "4. Management Team & Corporate Governance", None),
        ("4. PRODUCTS, COMMERCIAL FRANCHISES & CLINICAL PIPELINE", "5. Commercial Franchises & Clinical Pipeline",
         [("chart_05_dupixent_sanofi_bridge.png", "Global Dupixent Net Sales vs. REGN Sanofi Collaboration Revenue & Net Profit Share %"),
          ("chart_06_eylea_hd_transition.png", "U.S. EYLEA Franchise Crossover: EYLEA HD (8 mg) vs. Legacy EYLEA (2 mg)"),
          ("chart_07_libtayo_new_launches.png", "Diversification Engine: Libtayo Global Expansion & New Commercial Launches")]),
        ("5. CUSTOMERS, COLLABORATIONS & GO-TO-MARKET MODEL", "6. Customers, Collaborations & Go-to-Market Model", None),
        ("6. INDUSTRY OVERVIEW", "7. Industry Overview & Structural Trends", None),
        ("7. COMPETITIVE LANDSCAPE", "8. Competitive Landscape & Moat Assessment",
         [("chart_15_comps_growth_vs_multiple.png", "Large-Cap Biopharma Peer Valuation vs. Revenue Growth (EV/EBITDA vs. YoY Growth)"),
          ("chart_16_peer_forward_pe_bars.png", "Large-Cap Biopharma Forward P/E Comparison: REGN at 12.9x FY27E GAAP EPS")]),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "9. Market Opportunity (TAM / SAM / SOM)", None),
        ("9. RISK ASSESSMENT", "10. Comprehensive Risk Assessment", None),
    ]
    for src_key, display_title, charts_after in section_map:
        add_section_heading(doc, display_title)
        if src_key in res_sections:
            render_md_lines(doc, res_sections[src_key], fig_counter)
        if charts_after:
            for ch_f, ch_cap in charts_after:
                add_chart(doc, ch_f, fig_counter[0], ch_cap, width_in=5.8)
                fig_counter[0] += 1

    # ==========================================================================
    # SECTION 11: INTEGRATED FINANCIAL MODEL & PROJECTION ASSUMPTIONS (TASK 2)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "11. Financial Model Analysis & Five-Year Projections (FY2026E–FY2030E)")
    add_body_p(doc,
        "Our integrated 9-tab financial model (`REGN_Financial_Model_2026-11-30.xlsx`, 1,205 live formulas, zero errors) projects Regeneron across FY2026E–FY2030E from audited FY2023A–FY2025A and LTM Q3 2026A baselines. Every operating line is governed by a single dynamic workbook `Case` switch (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull), with Balance Sheet checks (`Assets - Liabilities - Equity = $0.00`), Cash Flow ending cash tie-outs (`$0.00`), and Geographic Revenue reconciliations (`$0.00`) verified across all nine columns and all three scenarios.")

    # Core Priority Charts 03 & 04
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", fig_counter[0],
              "Consolidated GAAP Revenue Mix by Product & Collaboration Line (FY2023A–FY2030E, Stacked Area)", width_in=5.9)
    fig_counter[0] += 1
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", fig_counter[0],
              "Consolidated GAAP Revenue by Geographic Attribution: U.S. vs. ROW (FY2023A–FY2030E)", width_in=5.9)
    fig_counter[0] += 1

    # Table: Complete Disaggregated Revenue Model (FY23A-FY30E)
    add_sub_heading(doc, "11.1 Revenue Disaggregation & Sanofi Collaboration Bridge (Base Case)")
    rev_tbl_rows = [
        ["Dupixent — Global End-Market (Sanofi)"] + fmt_row(ws_rev, 5),
        ["Kevzara — Global End-Market (Sanofi)"] + fmt_row(ws_rev, 7),
        ["EYLEA HD (8 mg) — U.S. Net Sales"] + fmt_row(ws_rev, 21),
        ["EYLEA (2 mg) — U.S. Net Sales"] + fmt_row(ws_rev, 22),
        ["Libtayo — Global (U.S. + ROW)"] + [f"${float(ws_rev.cell(24,c).value)+float(ws_rev.cell(25,c).value):,.1f}" for c in cols_s],
        ["Praluent & Evkeeza — U.S."] + [f"${float(ws_rev.cell(26,c).value)+float(ws_rev.cell(27,c).value):,.1f}" for c in cols_s],
        ["Lynozyfic, Pasatru & New Launches"] + fmt_row(ws_rev, 28),
        ["Total Net Product Sales (GAAP)"] + fmt_row(ws_rev, 29),
        ["Sanofi Collaboration Revenue (GAAP)"] + fmt_row(ws_rev, 30),
        ["Bayer Collaboration Revenue (GAAP)"] + fmt_row(ws_rev, 31),
        ["Other Collab. & Other Revenue (GAAP)"] + [f"${float(ws_rev.cell(32,c).value)+float(ws_rev.cell(34,c).value):,.1f}" for c in cols_s],
        ["Total Consolidated GAAP Revenue"] + fmt_row(ws_rev, 35),
    ]
    add_styled_table(
        doc, hdr_s, rev_tbl_rows, bold_rows={0, 7, 8, 11}, highlight_rows={11}, font_size=7.3,
        footnote="Source: FY2025 10-K, Q3 2026 10-Q/8-K, REGN Financial Model (Revenue Model tab, Base Case [ASSUMPTION]). Sanofi FY26E includes $1,000.0M Oct 2026 upfront."
    )

    # Profitability, R&D/SBC, EPS, Cash Flow, Balance Sheet Charts & Tables
    add_sub_heading(doc, "11.2 GAAP Income Statement, R&D Intensity & SBC Reconciliation")
    add_body_p(doc,
        "We anchor FY2026E operating expenses strictly to Regeneron's updated Q3 2026 guidance (GAAP R&D $6,668M vs. $6.60B–$6.735B guided; GAAP SG&A $2,795M vs. $2.73B–$2.86B guided; GAAP product gross margin 80.0%; GAAP COCM $1,010M; GAAP ETR 14.2%). Crucially, **Stock-Based Compensation ($993.7M in FY2025A; $1,018.0M in FY2026E growing +4%/yr to $1,191M by FY2030E) remains strictly expensed inside GAAP EBIT, EBITDA, Net Income, EPS, and DCF Unlevered Free Cash Flow**. GAAP and Non-GAAP metrics are explicitly separated and reconciled below.")
    add_chart(doc, "chart_08_margin_expansion.png", fig_counter[0],
              "GAAP Margin Trajectory: Gross, EBITDA, EBIT & Net Margin Inflection (FY2023A–FY2030E)", width_in=5.8)
    fig_counter[0] += 1
    add_chart(doc, "chart_09_rd_and_sbc_intensity.png", fig_counter[0],
              "Organic R&D Investment Intensity & Stock-Based Compensation as % of Revenue", width_in=5.8)
    fig_counter[0] += 1
    add_chart(doc, "chart_10_gaap_vs_nongaap_eps.png", fig_counter[0],
              "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY2023A–FY2030E; Explicit Reconciliation)", width_in=5.8)
    fig_counter[0] += 1

    # Cash Flow & Balance Sheet
    add_sub_heading(doc, "11.3 Cash Flow Generation, Capital Allocation & Fortress Balance Sheet")
    add_body_p(doc,
        "Regeneron's post-Development-Balance cash conversion is exceptional. Levered Free Cash Flow (CFO minus CapEx) scales from **$4,080.5M (FY2025A)** to **$6,237.2M (FY2026E)** and **$10,824.4M (FY2030E)**—representing **41.0% FCF margin** even while funding $1.06B–$1.32B/yr in U.S. R&D/manufacturing CapEx (satisfying Section 232 tariff-exemption commitments). Over FY2026E–FY2030E, our Base Case models **$18.25B in cumulative share repurchases** ($3.0B–$4.0B/yr, shrinking diluted share count from 106.1M to 98.9M) and **$2.16B in growing cash dividends** ($3.76/sh growing +6%/yr), while still building Net Cash from **$16.15B (Q3 2026A)** to **$40.2B by FY2030E**.")
    add_chart(doc, "chart_11_cash_flow_and_fcf.png", fig_counter[0],
              "Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow (FY2023A–FY2030E)", width_in=5.8)
    fig_counter[0] += 1
    add_chart(doc, "chart_12_capital_allocation_buybacks.png", fig_counter[0],
              "Shareholder Capital Returns (Buybacks + Dividends) & Diluted Share Count Trajectory", width_in=5.8)
    fig_counter[0] += 1
    add_chart(doc, "chart_13_balance_sheet_net_cash.png", fig_counter[0],
              "Fortress Balance Sheet: Cash & Marketable Securities vs. Total Gross Debt (FY2023A–FY2030E)", width_in=5.8)
    fig_counter[0] += 1

    # Condensed Balance Sheet Table
    bs_cols_t = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    bs_hdr_t = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    def fmt_bs(row):
        return [f"${float(ws_bs.cell(row, c).value or 0.0):,.1f}" for c in bs_cols_t]

    bs_tbl_rows = [
        ["Cash & Equivalents"] + fmt_bs(5),
        ["Marketable Sec. (ST+LT)"] + [f"${float(ws_bs.cell(6,c).value)+float(ws_bs.cell(11,c).value):,.1f}" for c in bs_cols_t],
        ["Total Cash & Mkt. Sec."] + fmt_bs(39),
        ["Accounts Receivable"] + fmt_bs(7),
        ["Inventories"] + fmt_bs(8),
        ["PP&E, Net"] + fmt_bs(12),
        ["Total Assets"] + fmt_bs(16),
        ["Total Gross Debt"] + fmt_bs(40),
        ["Total Liabilities"] + fmt_bs(28),
        ["Stockholders' Equity"] + fmt_bs(36),
        ["Net Cash"] + fmt_bs(41),
        ["Balance Check (= 0.0)"] + fmt_bs(38),
    ]
    add_styled_table(
        doc, bs_hdr_t, bs_tbl_rows, bold_rows={2, 6, 7, 9, 10, 11}, highlight_rows={2, 6, 10}, font_size=6.8,
        footnote="Source: FY2025 10-K, Q3 2026 10-Q (as of Sept 30, 2026), REGN Financial Model (Balance Sheet tab). Total Gross Debt = Senior Notes ($1,987M) + Tarrytown Finance Lease ($720M); excludes $266.8M ASC 842 operating leases."
    )

    # ==========================================================================
    # SECTION 12: MULTI-METHODOLOGY VALUATION ANALYSIS (TASK 3 + CHARTS 17, 28, 29, 30, 32)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "12. Valuation Analysis, Sensitivities & Price Target Derivation")

    val_sections = parse_md_sections(VAL_MD_PATH.read_text())
    for v_key, ch_list in [
        ("3. WACC BUILD & CAPITAL STRUCTURE METHODOLOGY", None),
        ("4. INTRINSIC VALUATION: DISCOUNTED CASH FLOW (DCF)",
         [("chart_17_dcf_valuation_bridge.png", "Base Case DCF Valuation Bridge: Enterprise Value ($117.6B) to Equity Value ($134.6B)"),
          ("chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. Terminal Growth Rate (g)"),
          ("chart_29_dcf_exit_mult_heatmap.png", "DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. FY30E Exit EV/EBITDA")]),
        ("5. RELATIVE VALUATION: COMPARABLE COMPANY ANALYSIS", None),
        ("6. VALUATION RECONCILIATION, PRICE TARGET & SCENARIO ANALYSIS",
         [("chart_32_valuation_football_field.png", "Regeneron (REGN) Valuation Football Field & Blended 12-Month Target ($1,280)"),
          ("chart_30_scenario_payoff.png", "Bear / Base / Bull Scenario Valuation Payoff & Probability-Weighted Expected Value ($1,307)")]),
        ("7. KEY CATALYSTS & VALUATION RISKS (NEXT 12–18 MONTHS)", None),
    ]:
        add_sub_heading(doc, v_key)
        if v_key in val_sections:
            render_md_lines(doc, val_sections[v_key], fig_counter)
        if ch_list:
            for ch_f, ch_cap in ch_list:
                add_chart(doc, ch_f, fig_counter[0], ch_cap, width_in=5.8)
                fig_counter[0] += 1

    # ==========================================================================
    # APPENDICES: DATA SOURCES & MANDATORY INSTITUTIONAL DISCLOSURES
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Data Sources & Primary Filing References")
    if "10. DATA SOURCES & REFERENCES" in res_sections:
        render_md_lines(doc, res_sections["10. DATA SOURCES & REFERENCES"], fig_counter)

    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status & Internal Review Notice:** This document is a preliminary research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for review and sign-off by `[ANALYST NAME — REVIEW REQUIRED]`. It has not been approved for external distribution, publication, or client circulation.",
        "**Not Investment Advice:** Nothing in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security. Equity investments—particularly in biotechnology and pharmaceuticals—carry substantial risks, including clinical trial failures, regulatory denials, patent expirations, pricing legislation, and capital loss.",
        "**Data Integrity & Accounting Basis:** Historical financial data are sourced strictly from Regeneron Pharmaceuticals, Inc.'s primary SEC filings (`FY2025 Form 10-K` filed February 4, 2026; `Q3 2026 Form 10-Q` and `Form 8-K` filed October 30, 2026; `2026 Proxy Statement Form DEF 14A` filed April 24, 2026) and verified market feeds (`Yahoo Finance` closing data as of November 27, 2026). All forward financial estimates, scenario parameters, and valuation multiples represent analyst assumptions tagged `[ASSUMPTION]`. GAAP and Non-GAAP figures are explicitly separated and reconciled; Stock-Based Compensation is treated strictly as an economic expense in GAAP earnings and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month expected return thresholds: **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), **SELL** (`<= -10.0%`).",
        "**Analyst Review Sign-Off:** `[ANALYST NAME — REVIEW REQUIRED]`  |  Review Date: `[DATE]`  |  Supervisory Analyst Sign-Off: `[PENDING]`.",
    ]
    for d_txt in disclaimers:
        add_bullet_p(doc, d_txt, glyph="▪", font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({fig_counter[0] - 1} figures embedded).")


if __name__ == "__main__":
    build_docx()
