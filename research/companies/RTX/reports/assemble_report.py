#!/usr/bin/env python3
"""
Task 5 Report Assembly: Programmatically generate RTX_Initiation_Report_2026-11-30.docx
Integrates Task 1 prose, Task 2/3 live Excel tables, Task 4 300-DPI PNG charts (all 21),
clickable SEC EDGAR hyperlinks, Page 1 institutional tear sheet, TOC field, and Disclosures appendix.
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
RTX_DIR = REPO_ROOT / "research/companies/RTX"
MODEL_PATH = RTX_DIR / "models/RTX_Financial_Model_2026-11-30.xlsx"
TASK1_MD = RTX_DIR / "reports/RTX_Research_Document_2026-11-30.md"
TASK3_MD = RTX_DIR / "reports/RTX_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = RTX_DIR / "reports/charts"
OUT_DOCX = RTX_DIR / "reports/RTX_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ACCENT_HEX = "BDD7EE"
ALT_HEX = "F5F7FA"
GRAY_HEX = "595959"
RED_HEX = "8B0000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0x8B, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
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
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.extend([r_fonts, color, u, sz])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = RGB_DARK):
    """Parse inline **bold**, *italic*, and `code` cleanly so ZERO raw markdown tokens remain."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*.*?\*\*|\*[^*]+?\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_styled_table(doc, headers: list[str], rows: list[list[str]], highlight_rows: set[int] | None = None, font_size: float = 8.0):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = ACCENT_HEX if is_hl else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(val).replace("`", "")
            is_b = is_hl or (clean_v.startswith("**") and clean_v.endswith("**"))
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


class FigureTracker:
    def __init__(self):
        self.num = 0

    def add_chart(self, doc, fname: str, title: str, source: str, width_in: float = 5.9):
        img_path = CHARTS_DIR / fname
        if not img_path.exists():
            return
        self.num += 1
        cap = doc.add_paragraph()
        cap.paragraph_format.space_before = Pt(6)
        cap.paragraph_format.space_after = Pt(2)
        cap.paragraph_format.keep_with_next = True
        rc = cap.add_run(f"Figure {self.num} — {title}")
        rc.bold = True
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = RGB_NAVY

        pic_p = doc.add_paragraph()
        pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pic_p.paragraph_format.space_before = Pt(0)
        pic_p.paragraph_format.space_after = Pt(2)
        pic_p.paragraph_format.keep_with_next = True
        pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

        src = doc.add_paragraph()
        src.paragraph_format.space_before = Pt(0)
        src.paragraph_format.space_after = Pt(6)
        rs = src.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.color.rgb = RGB_GRAY


def add_section_heading(doc, text: str, level: int = 1):
    clean_text = text.replace("`", "").replace("**", "")
    h = doc.add_heading(clean_text, level=level)
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY
        if level == 1:
            r.font.size = Pt(14)
        elif level == 2:
            r.font.size = Pt(11.5)
        else:
            r.font.size = Pt(10.5)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(3)
    return h


def render_markdown_sections(doc, md_text: str, chart_hooks: dict[str, list[tuple[str, str, str]]], figs: FigureTracker, skip_sections: set[str] | None = None):
    """Parse Task 1 / Task 3 markdown cleanly into native Word headings, paragraphs, bullets, and tables."""
    skip_sections = skip_sections or set()
    lines = md_text.splitlines()
    i = 0
    in_skip = False
    current_h2 = ""

    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        if line.startswith("# "):
            i += 1
            continue
        if line.startswith("**Date:") or line.startswith("**Ticker") or line.startswith("**Prepared") or line.startswith("**Status:") or line.startswith("**Linked Model:"):
            i += 1
            continue

        # Section Headings
        if line.startswith("## "):
            # Flush any pending charts for previous section
            if current_h2 in chart_hooks:
                for fn, title, src in chart_hooks.pop(current_h2):
                    figs.add_chart(doc, fn, title, src)
            h_txt = line[3:].strip()
            if any(s in h_txt for s in skip_sections):
                in_skip = True
                current_h2 = ""
            else:
                in_skip = False
                current_h2 = h_txt
                add_section_heading(doc, h_txt, level=2)
            i += 1
            continue

        if in_skip:
            i += 1
            continue

        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=3)
            i += 1
            continue

        # Markdown Table block
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            rows = []
            hl = set()
            for r_idx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                while len(cells) < len(hdrs):
                    cells.append("")
                if any(k in cells[0] for k in ("Total", "Blended", "Peer Median", "RTX Corp", "Prob.-Weighted", "Weighted Average Cost", "Implied Equity Value per Share")):
                    hl.add(r_idx)
                rows.append(cells[:len(hdrs)])
            add_styled_table(doc, hdrs, rows, highlight_rows=hl, font_size=7.6 if len(hdrs) >= 8 else 8.2)
            continue

        # Blockquote
        if line.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, line[2:].strip(), base_size=9.0, base_color=RGB_NAVY)
            i += 1
            continue

        # Bullet or numbered list
        if re.match(r"^(\s*[-*]\s+|\s*\d+\.\s+)", line):
            clean = re.sub(r"^(\s*[-*]\s+|\s*\d+\.\s+)", "", line).strip()
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            add_formatted_runs(p, clean, base_size=9.5)
            i += 1
            continue

        # Standard paragraph (skip raw italic *Source:* duplicates right under tables if needed, or format cleanly)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4.5)
        is_src = line.startswith("*Source:")
        add_formatted_runs(p, line, base_size=8.2 if is_src else 9.5, base_color=RGB_GRAY if is_src else RGB_DARK)
        i += 1

    if current_h2 in chart_hooks:
        for fn, title, src in chart_hooks.pop(current_h2):
            figs.add_chart(doc, fn, title, src)


def build_report():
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
    # Page setup: Letter, clean 0.65" margins for dense institutional layout (usable width = 7.2", charts <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Footer with Draft Notice + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   RTX Corporation (NYSE: RTX)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.5)
        r1.font.color.rgb = RGB_GRAY
        add_field(fp.add_run(), "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.5)
        r2.font.color.rgb = RGB_GRAY
        add_field(fp.add_run(), "NUMPAGES")

    style_norm = doc.styles["Normal"]
    style_norm.font.name = "Calibri"
    style_norm.font.size = Pt(9.5)
    style_norm.font.color.rgb = RGB_DARK

    figs = FigureTracker()

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    shade_cell(bc, "FDE8E8")
    set_cell_margins(bc, top=30, bottom=30, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.color.rgb = RGB_RED

    # Title Banner
    t_tbl = doc.add_table(rows=1, cols=1)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tc = t_tbl.rows[0].cells[0]
    shade_cell(tc, NAVY_HEX)
    set_cell_margins(tc, top=55, bottom=55, left=100, right=100)
    tp = tc.paragraphs[0]
    tp.paragraph_format.space_before = Pt(0)
    tp.paragraph_format.space_after = Pt(0)
    tr1 = tp.add_run("INITIATING COVERAGE   |   RTX CORPORATION (NYSE: RTX)")
    tr1.bold = True
    tr1.font.name = "Calibri"
    tr1.font.size = Pt(13.5)
    tr1.font.color.rgb = RGB_WHITE
    tp2 = tc.add_paragraph()
    tp2.paragraph_format.space_before = Pt(1)
    tp2.paragraph_format.space_after = Pt(0)
    tr2 = tp2.add_run("Aerospace & Defense — Commercial Propulsion, Avionics & Integrated Air/Missile Defense   |   November 30, 2026 (Market Close: November 27, 2026)")
    tr2.font.name = "Calibri"
    tr2.font.size = Pt(8.5)
    tr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(0)
    sp0.paragraph_format.space_after = Pt(3)

    # Top Split: Left (Rating Box + Analyst Review Block) | Right (Figure 1 Stock Price Chart)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_cell, right_cell = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_cell.width = Inches(2.9)
    right_cell.width = Inches(4.3)
    set_cell_margins(left_cell, top=20, bottom=20, left=20, right=60)
    set_cell_margins(right_cell, top=20, bottom=20, left=40, right=0)

    # Rating Box inside Left Cell
    r_box = left_cell.add_table(rows=9, cols=2)
    set_table_borders(r_box, border_color="D9E1F2")
    rating_rows = [
        ("Rating", "HOLD"),
        ("Price (2026-11-27)", "$198.48"),
        ("12M Target Price", "$190.00 (-4.3%)"),
        ("52-Week Range", "$166.74 – $226.88"),
        ("Diluted Market Cap", "$271.5B"),
        ("Enterprise Value", "$301.5B"),
        ("Net Debt / LTM EBITDA", "$28.2B (1.8x)"),
        ("Div. Yield / Total Ret.", "1.4% / -2.9%"),
        ("Bear / Base / Bull", "$142 / $190 / $238"),
    ]
    for idx_r, (k, v) in enumerate(rating_rows):
        c0, c1 = r_box.rows[idx_r].cells[0], r_box.rows[idx_r].cells[1]
        bg = ACCENT_HEX if idx_r in (0, 2) else (ALT_HEX if idx_r % 2 == 1 else "FFFFFF")
        shade_cell(c0, bg)
        shade_cell(c1, bg)
        set_cell_margins(c0, top=28, bottom=28, left=45, right=30)
        set_cell_margins(c1, top=28, bottom=28, left=30, right=45)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.space_after = Pt(0)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rk = p0.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.bold = idx_r in (0, 2)
        rv = p1.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.5 if idx_r == 0 else 8.0)
        rv.bold = True
        rv.font.color.rgb = RGB_NAVY if idx_r in (0, 2) else RGB_DARK

    # Analyst Review Block below Rating Box
    ap = left_cell.add_paragraph()
    ap.paragraph_format.space_before = Pt(5)
    ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Prepared for Review By:\n")
    ar1.bold = True
    ar1.font.size = Pt(7.8)
    ar1.font.color.rgb = RGB_NAVY
    ar2 = ap.add_run("[ANALYST NAME — REVIEW REQUIRED]\nReview Date: [DATE]  |  SEC CIK: 0000101829\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ar2.font.size = Pt(7.5)
    ar2.font.color.rgb = RGB_GRAY

    # Right Cell: Figure 1 Stock Chart
    figs.num = 1
    rcap = right_cell.paragraphs[0]
    rcap.paragraph_format.space_before = Pt(0)
    rcap.paragraph_format.space_after = Pt(1)
    r_ct = rcap.add_run("Figure 1 — RTX 24-Month Stock Price vs. S&P 500 & ITA ETF")
    r_ct.bold = True
    r_ct.font.size = Pt(8.0)
    r_ct.font.color.rgb = RGB_NAVY
    rpic = right_cell.add_paragraph()
    rpic.paragraph_format.space_before = Pt(0)
    rpic.paragraph_format.space_after = Pt(1)
    rpic.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    rsrc = right_cell.add_paragraph()
    rsrc.paragraph_format.space_before = Pt(0)
    rsrc.paragraph_format.space_after = Pt(0)
    r_st = rsrc.add_run("Source: Yahoo Finance (yfinance) daily closes through 2026-11-27.")
    r_st.italic = True
    r_st.font.size = Pt(7.0)
    r_st.font.color.rgb = RGB_GRAY

    # Section Bar: Thesis Headline
    bar_t = doc.add_table(rows=1, cols=1)
    bar_t.alignment = WD_TABLE_ALIGNMENT.CENTER
    bar_c = bar_t.rows[0].cells[0]
    shade_cell(bar_c, SUBHDR_HEX)
    set_cell_margins(bar_c, top=28, bottom=28, left=70, right=70)
    bar_p = bar_c.paragraphs[0]
    bar_p.paragraph_format.space_before = Pt(0)
    bar_p.paragraph_format.space_after = Pt(0)
    bar_r = bar_p.add_run("INITIATING COVERAGE — HOLD  |  RECORD $340B BACKLOG & POST-GTF FCF INFLECTION FULLY PRICED AT 4.94% 10Y YIELDS")
    bar_r.bold = True
    bar_r.font.size = Pt(8.8)
    bar_r.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating Coverage at HOLD ($190.00 Target Price, -4.3% Implied Return).** RTX Corporation is executing a textbook operational turnaround across its balanced commercial aerospace and defense portfolio, yet following a +61% TSR surge in 2025 and trading at $198.48 ($301.5B EV, 19.2x LTM GAAP EBITDA, 22.9x FY27E Adjusted P/E), future margin and cash-flow expansion is fully priced in under a 4.94% 10-Year Treasury yield regime (8.02% WACC). Our blended 12-month target ($190.00; 60% DCF / 40% Hybrid A&D Comps) matches our probability-weighted expected value ($190.03 across $142 Bear / $190 Base / $238 Bull).",
        "**GTF Powder Metal Overhang 93% Flushed, Unlocking Multi-Year FCF Inflection.** Pratt & Whitney reduced its remaining GTF customer compensation accrual from $2.8B (Q3 2023) to $0.7B (YE 2025) and just $0.2B at September 30, 2026 (Q3 2026 Form 10-Q, Note 16). With management raising FY2026 guidance three times to $97.0B–$97.5B sales, $7.65–$7.75 Adjusted EPS, and $9.0B–$9.2B FCF, we model FCF inflecting from $7.9B (FY25A) to $9.6B (FY26E), $12.2B (FY27E), and $17.8B by FY30E [ASSUMPTION].",
        "**Historic $340B Backlog (+27% YTD) Anchored by $74.4B in DoW Critical Munitions UCAs.** Q3 2026 defense bookings hit $59B ($96B in 9M 2026), propelled by four multi-year Department of War undefinitized contract actions for Tomahawk ($23.0B), AMRAAM ($20.7B), SM-6 ($24.4B), and SM-3 IB ($6.3B). Combined with Raytheon's +510 bps segment margin recovery (14.1% Q3 2026 ROS) and Collins' 18.2% 9M26 ROS, consolidated sales compound at 7.5% through FY30E ($127.3B) while GAAP EBIT margin expands from 10.5% to 15.0% [ASSUMPTION].",
        "**Key Risks & Re-Rating Triggers.** Near-term upside is capped by higher-for-longer interest rates (every +50 bps WACC trims DCF by ~$18/sh), U.S. Continuing Resolution delays (Dec 11, 2026 deadline), Executive Order 14372 defense buyback restrictions, airline solvency (Q3 2026 $363M P&W customer bankruptcy charge), and $6.1B+ in contested DCMA CAS claims. We would upgrade to BUY on pullbacks below $165/share or sustained Pratt & Whitney ROS >11.5% alongside 10Y yields below 4.25%.",
    ]
    for btxt in p1_bullets:
        bp = doc.add_paragraph()
        bp.paragraph_format.space_before = Pt(1.8)
        bp.paragraph_format.space_after = Pt(1.8)
        bp.paragraph_format.left_indent = Inches(0.12)
        bp.paragraph_format.first_line_indent = Inches(-0.12)
        rb = bp.add_run("■ ")
        rb.font.size = Pt(7.8)
        rb.font.color.rgb = RGB_NAVY
        add_formatted_runs(bp, btxt, base_size=7.9)

    # Page 1 Bottom Financial Summary Table (FY23A–FY28E live from Excel — ultra-compact so all 11 rows fit on Page 1!)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Summary Metrics ($M, exc. EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cur_ev = float(ws_dcf["C13"].value)
    cur_px = float(ws_dcf["C6"].value)
    p1_rows = [
        ["Total Net Sales ($M)"] + [f"${ws_is.cell(9, c).value:,.0f}" for c in p1_cols],
        ["YoY Revenue Growth (%)"] + ["+2.8%"] + [f"{ws_is.cell(10, c).value*100:+.1f}%" for c in p1_cols[1:]],
        ["GAAP Gross Margin (%)"] + [f"{ws_is.cell(15, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBIT ($M)"] + [f"${ws_is.cell(19, c).value:,.0f}" for c in p1_cols],
        ["GAAP EBIT Margin (%)"] + [f"{ws_is.cell(20, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [f"${ws_is.cell(37, c).value:,.0f}" for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(33, c).value:.2f}" for c in p1_cols],
        ["Adj. Diluted EPS (Non-GAAP)"] + [f"${ws_is.cell(45, c).value:.2f}" for c in p1_cols],
        ["Free Cash Flow ($M)"] + [f"${ws_cf.cell(38, c).value:,.0f}" for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [f"{cur_ev/ws_is.cell(37, c).value:.1f}x" for c in p1_cols],
        ["P / E (Non-GAAP Adj., x)"] + [f"{cur_px/ws_is.cell(45, c).value:.1f}x" for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 7, 8}, font_size=7.0)
    for r in tbl_p1.rows:
        for cell in r.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)
    fn_p1 = doc.add_paragraph()
    fn_p1.paragraph_format.space_before = Pt(0)
    fn_p1.paragraph_format.space_after = Pt(0)
    rfn = fn_p1.add_run("Note: 'A' = actual per SEC filings (FY25 Form 10-K, Q3 2026 Form 10-Q); 'E' = Base Case draft estimates [ASSUMPTION]. EV/EBITDA & P/E at $198.48 close (2026-11-27).")
    rfn.italic = True
    rfn.font.size = Pt(6.8)
    rfn.font.color.rgb = RGB_GRAY

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    add_field(toc_p.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
    toc_note = doc.add_paragraph()
    rtn = toc_note.add_run("Note: Table of Contents fields update automatically upon PDF/Word refresh. All figures reconciled to RTX_Financial_Model_2026-11-30.xlsx.")
    rtn.italic = True
    rtn.font.size = Pt(8.5)
    rtn.font.color.rgb = RGB_GRAY
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & SCENARIO OVERVIEW
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis & Key Catalysts", level=1)
    thesis_paras = [
        "**Balanced Aerospace & Defense Powerhouse Facing Valuation Gravity.** RTX Corporation enters 2027 with the strongest fundamental visibility in its post-2020 history. Across its three franchises—Collins Aerospace, Pratt & Whitney, and Raytheon—demand is firing simultaneously: commercial airline narrowbody/widebody aftermarket demand remains structurally elevated amid global airframe undersupply, while Western defense replenishment has pushed RTX's firm backlog up +$72 billion year-to-date to a record **$340 billion** (`$176B` commercial, `$164B` defense; `3.5x` LTM revenue visibility, per Q3 2026 Form 10-Q). Crucially, Pratt & Whitney has settled 93% of its original `$2.8 billion` GTF powder-metal customer compensation accrual (`$0.2B` remaining at Q3 2026), clearing the primary drag on free cash flow conversion.",
        "**Why We Initiate at HOLD ($190.00 Target Price, -4.3% Implied Return).** Despite modeling a robust Base Case—`7.5%` 5-year revenue CAGR (`$88.6B` FY25A to `$127.3B` FY30E), `+450 bps` GAAP operating margin expansion (`10.5%` to `15.0%`), and Free Cash Flow more than doubling from `$7.9B` to `$17.8B` `[ASSUMPTION]`—RTX's equity price (`$198.48`, `$301.5B` Enterprise Value) already discounts full execution across every business unit. With the U.S. 10-Year Treasury yield (`^TNX`) elevated at **`4.94%`** on November 27, 2026 (`WACC = 8.02%`), Perpetuity Growth DCF yields `$180.22/share` (`-9.2%`), Exit Multiple DCF (`15.5x` FY30E GAAP EBITDA) yields `$201.35/share` (`+1.4%`), and Hybrid Commercial/Defense Trading Comps yield `$186.51–$192.98/share`. Blending 60% DCF and 40% Comps produces our **$190.00** 12-month target price (`-4.3%` price return; `-2.9%` total return including `1.4%` dividend yield), placing RTX squarely in **HOLD** territory.",
    ]
    for tp_txt in thesis_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        add_formatted_runs(p, tp_txt, base_size=9.5)

    figs.add_chart(doc, "chart_06_backlog_evolution.png",
                   "RTX Firm Backlog Surge to $340B (Commercial vs. Defense) & Revenue Coverage",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case estimates [ASSUMPTION].")
    figs.add_chart(doc, "chart_07_gtf_powder_metal_accrual.png",
                   "Pratt & Whitney GTF Powder Metal Accrual Runoff ($2.8B to $0.2B) & FCF Inflection",
                   "RTX FY2025 Form 10-K Note 17, Q3 2026 Form 10-Q Note 16, internal model [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Verbatim with Inline Charts)
    # =========================================================================
    add_section_heading(doc, "2. Company Overview, Operations & Industry Analysis (Company 101)", level=1)
    t1_text = TASK1_MD.read_text(encoding="utf-8")
    t1_hooks = {
        "1. COMPANY OVERVIEW": [
            ("chart_03_revenue_by_product_stacked_area.png", "RTX Segment Revenue Mix (Collins, Pratt & Whitney, Raytheon, FY2023A–FY2030E)", "RTX FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q, internal model [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "RTX External Net Sales by Geographic Customer Location (FY2023A–FY2030E)", "RTX FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q Note 18, internal model [ASSUMPTION]."),
        ],
        "4. PRODUCTS, PROGRAMS & SERVICES": [
            ("chart_05_segment_ros_trajectory.png", "Operating Segment Profit Margin (ROS %) Expansion Across All Three Franchises", "RTX FY2025 Form 10-K Note 20, Q3 2026 Form 10-Q Note 18 & Q3 2026 Earnings Release."),
            ("chart_08_products_vs_services_mix.png", "Products vs. High-Margin Services Mix Shift (FY2023A–FY2030E)", "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal model [ASSUMPTION]."),
        ],
        "5. CUSTOMERS & GO-TO-MARKET STRATEGY": [
            ("chart_09_customer_channel_mix.png", "FY2025 Net Sales by Customer Channel — Balanced Commercial vs. Defense Mix", "RTX FY2025 Form 10-K Note 20."),
        ],
        "7. COMPETITIVE LANDSCAPE (HYBRID PEER POSITIONING)": [
            ("chart_18_peer_ev_ebitda_vs_margin.png", "Hybrid A&D Peer Positioning: LTM EV/EBITDA vs. EBITDA Margin", "Yahoo Finance (yfinance) as of 2026-11-27; RTX linked to Q3 2026 Form 10-Q."),
        ],
    }
    render_markdown_sections(doc, t1_text, t1_hooks, figs, skip_sections={"TABLE OF CONTENTS", "10. DATA SOURCES"})

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (Extracted from Excel)
    # =========================================================================
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenario Modeling", level=1)

    add_section_heading(doc, "3.1 Historical Performance & Base Case Projection Assumptions [ASSUMPTION]", level=2)
    fin_prose = [
        "**Revenue Growth & Segment Drivers (`7.5%` FY25A–FY30E CAGR):** Our Base Case anchors FY2026E consolidated net sales at **$97,285 million** (`+9.8%` reported, `+10.8%` organic—dead center of management's thrice-raised `$97.0B–$97.5B` guidance per the Q3 2026 Earnings Release). Across FY2027E–FY2030E, Raytheon leads top-line expansion (`+9.2%` FY27E tapering to `+6.2%` FY30E) as `$74.4B` in multi-year DoW Critical Munitions UCAs (Tomahawk, AMRAAM, SM-6, SM-3 IB) ramp factory deliveries. Pratt & Whitney compounds at `7.5%` (`FY26E–FY30E`) on double-digit GTF/V2500 aftermarket growth and F135 ECU modernization, while Collins Aerospace compounds at `6.5%` post-2025 divestitures on narrowbody/widebody OE ramps and cabin retrofits `[ASSUMPTION]`.",
        "**Margin Bridge & GAAP vs. Non-GAAP Reconciliation:** Consolidated GAAP operating margin expands `+450 bps` from `10.5%` (FY25A) to `11.4%` (FY26E) and **`15.0%` by FY30E** (`$19,141M` GAAP EBIT; `18.8%` GAAP EBITDA margin). Three structural engines drive this expansion: (1) Services mix rising from `27.6%` to `30.0%` (carrying `~1,400 bps` higher gross margin than Products); (2) SG&A leverage (`6.9%` FY25A -> `6.2%` FY30E) via RTX's CORE operating system; and (3) gradual step-down in non-cash acquisition accounting amortization from `$2,005M` (FY25A) to `$1,500M` (FY30E) as 2018 Rockwell Collins and 2020 Raytheon intangibles roll off. Stock-Based Compensation (`$519M` FY25A -> `$790M` FY30E) remains **strictly expensed** in GAAP EBIT, EBITDA, and DCF UFCF. On a Non-GAAP Adjusted basis (excluding acquisition amortization and restructuring/bankruptcy charges), Adjusted Diluted EPS grows from `$6.29` (FY25A) to **$7.71** (FY26E, matching `$7.65–$7.75` guidance) and **$12.28** by FY30E (`14.3%` 5-year CAGR) `[ASSUMPTION]`.",
    ]
    for fp_t in fin_prose:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4.5)
        add_formatted_runs(p, fp_t, base_size=9.5)

    figs.add_chart(doc, "chart_02_total_revenue_growth.png",
                   "Consolidated Net Sales & YoY Growth Trajectory (FY2023A–FY2030E, Base Case)",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")

    # Full Extracted Income Statement Table (FY23A–FY30E)
    add_section_heading(doc, "3.2 Consolidated Income Statement (U.S. GAAP Primary + Non-GAAP Memo)", level=2)
    m_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    m_hdrs = ["Income Statement ($M, exc. EPS)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_spec = [
        (7, "Products Sales", "usd"), (8, "Services Sales", "usd"), (9, "Total Net Sales", "usd"),
        (13, "Total Cost of Sales", "usd"), (14, "Gross Profit", "usd"), (15, "Gross Margin %", "pct"),
        (16, "Research & Development", "usd"), (17, "SG&A Expense", "usd"), (18, "Other Operating Income (Exp.)", "usd"),
        (19, "Operating Income (GAAP EBIT)", "usd"), (20, "GAAP EBIT Margin %", "pct"),
        (21, "Non-Service Pension Income", "usd"), (22, "Interest Expense, net", "usd"),
        (23, "Pre-Tax Income (EBT)", "usd"), (24, "Income Tax Expense", "usd"),
        (28, "Net Income (Attributable to RTX)", "usd"), (31, "Diluted Shares (M)", "sh"),
        (33, "Diluted EPS (GAAP)", "eps"), (37, "Memo: GAAP EBITDA", "usd"),
        (40, "Memo: Acq. Intangible Amort.", "usd"), (45, "Memo: Adjusted Diluted EPS", "eps"),
    ]
    is_rows = []
    for r_i, lbl, fmt in is_spec:
        row_v = [lbl]
        for c in m_cols:
            v = ws_is.cell(r_i, c).value
            if fmt == "usd": row_v.append(f"{v:,.0f}")
            elif fmt == "pct": row_v.append(f"{v*100:.1f}%")
            elif fmt == "sh": row_v.append(f"{v:,.1f}")
            else: row_v.append(f"${v:.2f}")
        is_rows.append(row_v)
    add_styled_table(doc, m_hdrs, is_rows, highlight_rows={2, 9, 15, 17, 20}, font_size=6.8)

    figs.add_chart(doc, "chart_10_gross_and_ebit_margins.png",
                   "GAAP Gross, EBITDA, EBIT & Non-GAAP Adjusted Margin Expansion (FY2023A–FY2030E)",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    figs.add_chart(doc, "chart_11_gaap_vs_adjusted_eps.png",
                   "GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS Bridge (FY2023A–FY2030E)",
                   "RTX FY2025 Form 10-K, Q3 2026 Earnings Release, internal Base Case model [ASSUMPTION].")
    figs.add_chart(doc, "chart_12_opex_intensity.png",
                   "Operating Expense Leverage — R&D and SG&A as % of Consolidated Net Sales",
                   "RTX FY2025 Form 10-K, internal Base Case model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Section
    add_section_heading(doc, "3.3 Cash Flow Inflection, Balance Sheet Deleveraging & Capital Allocation", level=2)
    cf_prose = (
        "**Multi-Year Cash Flow Inflection & Deleveraging Trajectory:** With the GTF powder-metal customer compensation accrual down to `$0.2B` at Q3 2026 and the July 2025 Reconciliation Act restoring immediate U.S. R&D tax expensing, RTX's Free Cash Flow (CFO less CapEx) inflects sharply from `$7,940M` (`9.0%` margin) in FY2025A to `$9,590M` (`9.9%`) in FY2026E, `$12,239M` (`11.6%`) in FY2027E, and **`$17,790M` (`14.0%` margin; `118%` GAAP NI conversion) by FY2030E** `[ASSUMPTION]`. Capital expenditures step up modestly to `2.8%–3.1%` of sales (`$2.9B–$3.6B/yr`) to fund DoW Tomahawk/AMRAAM/SM-6 munitions factories and GTF MRO shops. We project `$9.0B` in cumulative gross debt retirement across FY2026E–FY2030E (`$37.4B` Q3 26A -> `$28.9B` FY30E), steady `~5%` annual dividend growth (`$3.76B` -> `$4.55B`), and a measured buyback resumption starting in FY2027E (`$1.5B` scaling to `$4.5B` by FY30E, reflecting near-term EO 14372 caution in FY2026E)."
    )
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4.5)
    add_formatted_runs(p, cf_prose, base_size=9.5)

    cf_spec = [
        (7, "Consolidated Net Income", "usd"), (8, "Depreciation & Amortization", "usd"),
        (9, "Stock-Based Compensation", "usd"), (20, "Cash Flow from Operations (CFO)", "usd"),
        (22, "Capital Expenditures", "usd"), (25, "Cash Flow from Investing (CFI)", "usd"),
        (27, "Net Debt Issuance / (Repayment)", "usd"), (28, "Dividends Paid", "usd"),
        (29, "Share Repurchases", "usd"), (31, "Cash Flow from Financing (CFF)", "usd"),
        (35, "Ending Cash & Equivalents", "usd"), (38, "Free Cash Flow (CFO - CapEx)", "usd"),
        (39, "Free Cash Flow Margin %", "pct"),
    ]
    cf_rows = []
    for r_i, lbl, fmt in cf_spec:
        row_v = [lbl]
        for c in m_cols:
            v = ws_cf.cell(r_i, c).value
            row_v.append(f"{v*100:.1f}%" if fmt == "pct" else f"{v:,.0f}")
        cf_rows.append(row_v)
    add_styled_table(doc, ["Cash Flow Statement ($M)"] + m_hdrs[1:], cf_rows, highlight_rows={3, 10, 11}, font_size=6.8)

    # Balance Sheet Summary Table
    bs_spec = [
        (7, "Cash & Cash Equivalents", "usd"), (12, "Total Current Assets", "usd"),
        (14, "Fixed Assets (PP&E), net", "usd"), (16, "Goodwill", "usd"),
        (17, "Intangible Assets, net", "usd"), (19, "Total Assets", "usd"),
        (27, "Total Current Liabilities", "usd"), (28, "Long-Term Debt (NC)", "usd"),
        (32, "Total Liabilities", "usd"), (39, "Shareowners' Equity (RTX)", "usd"),
        (40, "Noncontrolling Interest", "usd"), (43, "Balance Check (= 0.00)", "usd"),
        (44, "Total Gross Debt", "usd"), (45, "Net Debt (Debt - Cash)", "usd"),
        (46, "Net Debt / GAAP EBITDA", "mult"),
    ]
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = []
    for r_i, lbl, fmt in bs_spec:
        row_v = [lbl]
        for c in m_cols:
            v = ws_bs.cell(r_i, c).value
            row_v.append(f"{v:.1f}x" if fmt == "mult" else f"{v:,.0f}")
        bs_rows.append(row_v)
    add_styled_table(doc, bs_hdrs, bs_rows, highlight_rows={5, 11, 13}, font_size=6.8)

    figs.add_chart(doc, "chart_13_cfo_capex_fcf.png",
                   "Cash Flow Inflection: Operating Cash Flow, CapEx & Free Cash Flow (FY2023A–FY2030E)",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    figs.add_chart(doc, "chart_14_deleveraging_profile.png",
                   "Balance Sheet Deleveraging Post-$10B ASR — Gross Debt, Net Debt & Leverage Ratio",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    figs.add_chart(doc, "chart_15_debt_maturity_profile.png",
                   "Long-Term Debt Maturity Ladder (12-Year Avg. Maturity, 4.5% Avg. Coupon)",
                   "RTX FY2025 Form 10-K Note 9 ($37,777M total principal as of December 31, 2025).")
    figs.add_chart(doc, "chart_16_capital_allocation.png",
                   "Capital Allocation Deployment Across CapEx, Dividends, Debt Paydown & Buybacks",
                   "RTX FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")

    # Section 3.4 Scenario Analysis
    add_section_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis (Live Model Case Toggle)", level=2)
    scen_rows = [
        ["Bear Case (Case = 1)", "25%", "5.3%", "12.3%", "$114,514", "$13,396", "$8.99", "$141.73 ($142)", "-28.5% (SELL)"],
        ["Base Case (Case = 2)", "50%", "7.5%", "15.0%", "$127,339", "$17,790", "$12.28", "$190.37 ($190)", "-4.3% (HOLD)"],
        ["Bull Case (Case = 3)", "25%", "9.2%", "17.1%", "$137,603", "$21,463", "$15.21", "$237.66 ($238)", "+19.9% (BUY)"],
        ["Prob.-Weighted EV", "100%", "7.4%", "14.9%", "$126,699", "$17,610", "$12.19", "$190.03", "-4.3% (HOLD)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E EBIT%", "FY30E Rev", "FY30E FCF", "FY30E Adj EPS", "Implied Price", "vs. $198.48"],
        scen_rows,
        highlight_rows={1, 3},
        font_size=7.4,
    )
    figs.add_chart(doc, "chart_17_scenario_comparison.png",
                   "Bear / Base / Bull Scenario Comparison — FY2030E Revenue, FCF & Implied Share Price",
                   "RTX_Financial_Model_2026-11-30.xlsx (live Case=1/2/3 toggle; Prob.-Weighted Expected Value = $190.03).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 Prose + Inline Valuation Charts)
    # =========================================================================
    add_section_heading(doc, "4. Multi-Methodology Valuation Analysis", level=1)
    t3_text = TASK3_MD.read_text(encoding="utf-8")
    t3_hooks = {
        "3. DISCOUNTED CASH FLOW (DCF) VALUATION": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Perpetuity DCF 5×5 Live Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)", "RTX_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT matrix; center = $180.22)."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS (HYBRID A&D PEER GROUP)": [
            ("chart_19_peer_multiples_bar.png", "Peer Trading Multiples Comparison — LTM EV/EBITDA & Forward P/E Across 9 Hybrid Peers", "Yahoo Finance (yfinance) as of 2026-11-27; RTX linked to internal model."),
        ],
        "5. BLENDED TARGET PRICE, FOOTBALL FIELD & SCENARIO ANALYSIS": [
            ("chart_32_valuation_football_field.png", "RTX Multi-Methodology Valuation Football Field ($190.00 12M Target vs. $198.48 Current)", "RTX_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; 60% DCF / 40% Hybrid Comps)."),
        ],
    }
    render_markdown_sections(doc, t3_text, t3_hooks, figs, skip_sections=set())

    doc.add_page_break()

    # =========================================================================
    # APPENDICES: A (MODEL SCHEDULES), B (DATA SOURCES HYPERLINKS), C (DISCLOSURES)
    # =========================================================================
    add_section_heading(doc, "Appendix A: Segment Revenue & Backlog Detail (Extracted from Model)", level=1)
    seg_hdrs = ["Segment & Backlog ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    seg_rows = []
    for r_i, lbl in [
        (7, "Collins Aerospace Sales"), (8, "Pratt & Whitney Sales"), (9, "Raytheon Sales"),
        (11, "Eliminations & Other"), (12, "Total Consolidated Net Sales"),
        (29, "United States (Customer Loc.)"), (30, "Europe (incl. NATO / Airbus)"),
        (31, "Asia Pacific"), (32, "Middle East & North Africa"), (33, "Other Regions"),
        (40, "Commercial Backlog ($M)"), (41, "Defense Backlog ($M)"), (42, "Total Firm Backlog ($M)"),
    ]:
        seg_rows.append([lbl] + [f"{ws_rev.cell(r_i, c).value:,.0f}" for c in m_cols])
    add_styled_table(doc, seg_hdrs, seg_rows, highlight_rows={4, 12}, font_size=6.8)

    add_section_heading(doc, "Appendix B: Data Sources & Primary SEC References", level=1)
    sources_list = [
        ("RTX Corporation FY2025 Form 10-K (filed February 6, 2026)", "https://www.sec.gov/Archives/edgar/data/101829/000010182926000006/rtx-20251231.htm"),
        ("RTX Corporation Q3 2026 Form 10-Q (filed October 20, 2026)", "https://www.sec.gov/Archives/edgar/data/101829/000010182926000031/rtx-20260930.htm"),
        ("RTX Corporation Q3 2026 Earnings Release (Form 8-K, Exhibit 99.1, filed October 20, 2026)", "https://www.sec.gov/Archives/edgar/data/101829/000010182926000030/a2026-10x208xkerexhibit99.htm"),
        ("RTX Corporation Q4 & FY2025 Earnings Release (Form 8-K, Exhibit 99.1, filed January 27, 2026)", "https://www.sec.gov/Archives/edgar/data/101829/000010182926000003/a2026-01x278xkerexhibit99.htm"),
        ("RTX Corporation FY2026 Proxy Statement (DEF 14A, filed March 9, 2026)", "https://www.sec.gov/Archives/edgar/data/101829/000130817926000036/rtx014050-def14a.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000101829)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000101829.json"),
        ("Yahoo Finance Market & Peer Data (RTX, ^GSPC, ITA, ^TNX, 9 Hybrid Peers as of November 27, 2026)", "https://finance.yahoo.com/quote/RTX"),
    ]
    for label, url in sources_list:
        sp = doc.add_paragraph(style="List Bullet")
        sp.paragraph_format.space_before = Pt(1.5)
        sp.paragraph_format.space_after = Pt(2)
        add_hyperlink(sp, label, url)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading decisions prior to independent human review.",
        "**Not Investment Advice / No Solicitation:** This internal draft is prepared strictly for informational and analytical workflow purposes and does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security or financial instrument. Any investment decision carries the risk of principal loss.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumption Methodology:** Historical financial statements and segment disclosures are extracted from primary SEC EDGAR filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, FY2026 DEF 14A, and Form 8-K earnings releases) and verified deterministically against live SEC EDGAR XBRL feeds. GAAP and Non-GAAP Adjusted metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. All forward-looking estimates, TAM sizings, and scenario parameters represent illustrative draft assumptions ([ASSUMPTION]) subject to human analyst sign-off. Market prices, peer multiples, FX rates (EUR/USD 1.0910), and U.S. 10-Year Treasury yields (^TNX 4.936%) reflect market close on November 27, 2026.",
        "**Standardized Rating Definitions:** BUY = 12-month expected price return >= +15.0%; HOLD = 12-month expected price return between -10.0% and +15.0%; SELL = 12-month expected price return <= -10.0%.",
        "**Analyst Review & Supervisory Sign-Off Block:** Primary Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [SUPERVISORY REVIEW — PENDING]  |  Review Date: [DATE]  |  Model File: RTX_Financial_Model_2026-11-30.xlsx.",
    ]
    for dtxt in disclosures:
        dp = doc.add_paragraph()
        dp.paragraph_format.space_after = Pt(4)
        add_formatted_runs(dp, dtxt, base_size=8.5, base_color=RGB_GRAY)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled {OUT_DOCX} cleanly with {figs.num} embedded 300-DPI figures!")


if __name__ == "__main__":
    build_report()
