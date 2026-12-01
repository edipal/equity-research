#!/usr/bin/env python3
"""
Task 5 Institutional Report Assembly Script for
The Estée Lauder Companies Inc. (NYSE: EL).

Programmatically assembles:
  research/companies/EL/reports/EL_Initiation_Report_2026-11-30.docx

Integrates:
  - Page 1: INITIATING COVERAGE tear-sheet (Sell, $94.00 PT, Figure 1, 4 bullets, summary table)
  - Page 2: Table of Contents (Word TOC field)
  - Section 1: Investment Thesis & Key Risks
  - Section 2: Company 101 (reusing Task 1 Research Document prose verbatim, cleanly styled)
  - Section 3: Financial Analysis, Projection Assumptions & Scenarios (extracted live from Excel)
  - Section 4: Valuation Analysis (WACC, DCF, 5x5 Sensitivities, 10-Peer Comps, Football Field)
  - Appendix A: Data Sources & Primary References (clickable hyperlinks, zero Drive URLs)
  - Appendix B: Disclosures & Important Disclaimers (mandatory draft & analyst sign-off)
"""

from __future__ import annotations

import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
EL_DIR = REPO_ROOT / "research" / "companies" / "EL"
MODEL_PATH = EL_DIR / "models" / "EL_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = EL_DIR / "reports" / "EL_Research_Document_2026-11-30.md"
VAL_MD = EL_DIR / "reports" / "EL_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = EL_DIR / "reports" / "charts"
OUT_DOCX = EL_DIR / "reports" / "EL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = RGB_DARK):
    """Parse **bold**, *italic*, and `code` cleanly without leaving any raw markdown tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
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


def add_h1(doc: Document, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    # Bottom navy border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h2(doc: Document, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_h3(doc: Document, title: str):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_body(doc: Document, text: str, space_after: float = 4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=9.5)
    return p


def add_bullet(doc: Document, text: str, symbol: str = "•"):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(f"{symbol} ")
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(9.5)
    r_sym.font.bold = True
    r_sym.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=9.5)
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *, font_size: float = 8.0, highlight_last: bool = False, bold_rows: set[int] | None = None, align_right_from: int = 1):
    bold_rows = bold_rows or set()
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t)

    # Header row
    hdr_row = t.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("*", "").replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, rdata in enumerate(rows):
        row = t.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_last = highlight_last and (i == len(rows) - 1)
        is_bold = is_last or (i in bold_rows)
        bg = MBLUE_HEX if is_last else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_bold or ("**" in str(val))
            r.font.color.rgb = RGB_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)
    return t


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.9):
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_s = p_src.add_run(f"Source: {source}")
    r_s.font.name = "Calibri"; r_s.font.size = Pt(8.0); r_s.font.italic = True; r_s.font.color.rgb = RGB_GREY


def render_md_section(doc: Document, md_text: str, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None):
    """Convert clean markdown text (headings, bullets, tables, prose) to native python-docx elements with zero raw syntax."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Skip markdown tables into native Word table
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-|]+\|$", lines[i + 1].strip()):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl_last = bool(trows and any(k in trows[-1][0].lower() for k in ("total", "consolidated", "blended", "probability-weighted")))
            add_styled_table(doc, hdrs, trows, font_size=7.8, highlight_last=hl_last)
            continue
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
        elif ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
        elif ln.startswith("## "):
            title = ln[3:].strip()
            add_h1(doc, title)
            for hook_key, charts in chart_hooks.items():
                if hook_key.lower() in title.lower():
                    for fn, cap, src in charts:
                        add_chart(doc, fn, cap, src)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip())
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), symbol="▪")
        else:
            add_body(doc, ln)
        i += 1


def fmt_usd(v):
    if v is None:
        return "—"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return "NM" if v == "NM" else "—"
    return f"{v*100:.1f}%"


def fmt_eps(v):
    if v is None:
        return "—"
    return f"${v:.2f}" if v >= 0 else f"(${abs(v):.2f})"


def main():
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

    # Configure Page Margins (0.65" top/bottom, 0.70" left/right -> 7.1" content width, charts capped at <=6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  THE ESTÉE LAUDER COMPANIES INC. (NYSE: EL)  |  NOVEMBER 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = RGB_GREY

        # Running Footer with PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.5); r2.font.color.rgb = RGB_GREY
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = RGB_GREY
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR-SHEET
    # =========================================================================
    # Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.cell(0, 0)
    shade_cell(c_dr, RED_HEX)
    set_cell_margins(c_dr, top=40, bottom=40, left=80, right=80)
    p_dr = c_dr.paragraphs[0]; p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.bold = True; r_dr.font.color.rgb = RGB_WHITE

    # Header Masthead Table (Left: INITIATING COVERAGE + Company Title; Right: SELL Rating Box)
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_mast.cell(0, 0), t_mast.cell(0, 1)
    c_l.width = Inches(4.9); c_r.width = Inches(2.2)
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, LBLUE_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_r, top=80, bottom=80, left=80, right=80)

    pl1 = c_l.paragraphs[0]; pl1.paragraph_format.space_after = Pt(2)
    rl1 = pl1.add_run("INITIATING COVERAGE  |  CONSUMER STAPLES / PRESTIGE BEAUTY")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    pl2 = c_l.add_paragraph(); pl2.paragraph_format.space_after = Pt(2)
    rl2 = pl2.add_run("The Estée Lauder Companies Inc. (NYSE: EL)")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(15.5); rl2.font.bold = True; rl2.font.color.rgb = RGB_WHITE
    pl3 = c_l.add_paragraph(); pl3.paragraph_format.space_after = Pt(0)
    rl3 = pl3.add_run("Beauty Reimagined Turnaround Inflecting, But Shares Priced Beyond Perfection")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(9.5); rl3.font.italic = True; rl3.font.color.rgb = RGB_WHITE

    pr1 = c_r.paragraphs[0]; pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr1.paragraph_format.space_after = Pt(1)
    rr1 = pr1.add_run("RATING: SELL")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = RGB_RED
    pr2 = c_r.add_paragraph(); pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr2.paragraph_format.space_after = Pt(1)
    rr2 = pr2.add_run("12M Target Price: $94.00")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11); rr2.font.bold = True; rr2.font.color.rgb = RGB_NAVY
    pr3 = c_r.add_paragraph(); pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER; pr3.paragraph_format.space_after = Pt(0)
    rr3 = pr3.add_run("Current: $114.94 (-18.2%)")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(9.2); rr3.font.bold = True; rr3.font.color.rgb = RGB_DARK

    # Key Metadata & Market Data Bar
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(4); p_meta.paragraph_format.space_after = Pt(4)
    add_formatted_runs(
        p_meta,
        "**Date:** November 30, 2026  |  **Analyst:** [ANALYST NAME — REVIEW REQUIRED]  |  **52W Range:** $66.22–$121.64  |  "
        "**Market Cap:** $42,273.8M  |  **Enterprise Value:** $46,326.8M  |  **Diluted Shares:** 367.79M  |  **Div Yield:** 1.2% ($1.40/sh)",
        base_size=8.0, base_color=RGB_GREY
    )

    # 4 Quantified Executive Bullets (■)
    p_b_hdr = doc.add_paragraph()
    p_b_hdr.paragraph_format.space_before = Pt(2); p_b_hdr.paragraph_format.space_after = Pt(2)
    rbh = p_b_hdr.add_run("INVESTMENT SUMMARY")
    rbh.font.name = "Calibri"; rbh.font.size = Pt(9.8); rbh.font.bold = True; rbh.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Initiating at Sell with a $94.00 12-Month Price Target (-18.2% Downside):** While CEO Stéphane de La Faverie's Beauty Reimagined turnaround has clearly inflected operations—Q1 FY2027 sales accelerated +7% reported (+6% organic), GAAP gross margin jumped +230 bps to 75.7%, and Fragrance surged +20% organically—a +73.6% stock rally off the 52-week low ($66.22) to $114.94 has outrun fundamentals.",
        "**Full Credit for Management's FY2030 Ambition Still Yields Downside:** Our Base Case models 4.9% 5Y revenue CAGR ($15.05B FY26A to $19.12B FY31E), 77.3% gross margin, and 17.6% FY31E GAAP EBIT margin (inside Nov 4, 2026 CMD targets of 16.5%–18.5%), yet Perpetuity DCF (10.32% WACC, 2.75% g, SBC strictly expensed) yields $72.88/sh and our 50/30/20 blend with 10-peer FY28E EV/EBITDA ($128.28 at 15.2x) and Forward P/E ($96.82 at 21.8x) yields $94.29 ($94.00 rounded).",
        "**Elevated Multiples & Asymmetric Skew:** At 33.5x FY2027E Adjusted EPS ($3.43; 38.0x GAAP EPS $3.03) and 25.9x FY2028E Adjusted EPS ($4.44), EL trades at a +54% Forward P/E premium to the 10-peer median (21.8x) and virtually at our Bull Case ($117.00, +1.8%), leaving -40.0% downside to our Bear Case ($69.00) if China/Travel Retail or tariffs disappoint.",
        "**Below-the-Line Drags & Governance Cap Re-Rating:** A 33.5% FY27E effective tax rate (improving gradually to 28.5% by FY31E), $7,251M gross debt ($1.2B maturing in FY27–FY28), razor-thin trademark impairment cushions (Dr.Jart+ 4%, Too Faced 13%, TOM FORD 19%), and ~82% Lauder family voting control cap multiple expansion and eliminate takeover optionality.",
    ]
    for b in p1_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.13)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.0)
        p.paragraph_format.line_spacing = 1.05
        r_sym = p.add_run("■ ")
        r_sym.font.name = "Calibri"; r_sym.font.size = Pt(8.3); r_sym.font.bold = True; r_sym.font.color.rgb = RGB_NAVY
        add_formatted_runs(p, b, base_size=8.3)

    # Figure 1 Embedded Compactly on Page 1
    add_chart(
        doc, "chart_01_stock_price_performance.png",
        "Figure 1 — NYSE: EL 24-Month Stock Performance vs. S&P 500 & Consumer Staples (XLP)",
        "Yahoo Finance (yfinance) daily closes through 2026-11-30; Analyst Model.",
        width_inches=4.25
    )

    # Page 1 Financial Summary Table (FY24A - FY29E)
    p1_cols = [4, 5, 6, 8, 9, 10]
    p1_hdrs = ["Key Financials ($M, FY End Jun 30)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E"]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_usd(ws_is.cell(6, c).value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income ($M)"] + [fmt_usd(ws_is.cell(17, c).value) for c in p1_cols],
        ["Adjusted Operating Margin (Non-GAAP)"] + [fmt_pct(ws_is.cell(37, c).value) for c in p1_cols],
        ["Adjusted EBITDA ($M, Incl. SBC)"] + [fmt_usd(ws_is.cell(41, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(32, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + [fmt_eps(ws_is.cell(45, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_usd(ws_cf.cell(21, c).value) for c in p1_cols],
        ["P / E (Adjusted Diluted EPS, at $114.94)"] + [f"{114.94 / ws_is.cell(45, c).value:.1f}x" for c in p1_cols],
    ]
    t_p1 = add_styled_table(doc, p1_hdrs, p1_rows, font_size=7.3, bold_rows={0, 7, 9})
    for row in t_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=55, right=55)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents updates automatically on LibreOffice PDF export / Microsoft Word field refresh. All financial forecasts, valuation multiples, and scenario targets are tagged [ASSUMPTION] and staged strictly as an internal draft for human analyst review.")

    # Quick Section Outline Box on Page 2
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear-Sheet — Rating (Sell), $94.00 Target, Investment Summary & Key Financials"],
        ["Section 1", "Investment Thesis, Turnaround Inflection Debate, Catalysts & Key Risks"],
        ["Section 2", "Company 101 — Overview, History, Management, Products, Go-to-Market, Industry, Peers & TAM"],
        ["Section 3", "Financial Analysis, Projection Assumptions (FY2027E–FY2031E) & Bear/Base/Bull Scenarios"],
        ["Section 4", "Valuation Analysis — Gross-Cap WACC, Perpetuity & Exit DCF, 5×5 Sensitivities, 10-Peer Comps & Football Field"],
        ["Appendix A", "Primary Data Sources, SEC EDGAR Filings & Market References (Clickable Hyperlinks)"],
        ["Appendix B", "Disclosures, Methodology Guardrails & Important Disclaimers (DRAFT Review Sign-Off)"],
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Primary Deliverables"], toc_rows, font_size=8.5, align_right_from=2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & TURNAROUND DEBATE")
    add_body(
        doc,
        "We initiate coverage of **The Estée Lauder Companies Inc. (NYSE: EL)** with a **Sell** rating and a **12-month Price Target of $94.00** "
        "(unrounded blended target: **$94.29**), representing **-18.2% price downside** (-17.0% total return including the 1.2% annualized dividend yield) "
        "from the November 30, 2026 closing price of **$114.94** (prior close $111.67 on November 27, 2026). After a brutal three-year downturn driven by "
        "Hainan travel retail destocking, Mainland China macroeconomic weakness, and department store share losses, Estée Lauder is genuinely turning the "
        "corner operationally under CEO **Stéphane de La Faverie** and CFO **Akhil Shrivastava**. However, Wall Street has aggressively front-run the "
        "turnaround: shares have surged **+73.6% from their 52-week low ($66.22)** to trade at **33.5x FY2027E Adjusted EPS ($3.43)** and **25.9x FY2028E "
        "Adjusted EPS ($4.44)**—leaving zero margin of safety in a 4.92% 10-year Treasury yield environment."
    )
    add_h2(doc, "Four Core Pillars Behind Our Sell Initiation")
    pillars = [
        "**Pillar 1 — Priced Beyond Perfection After a +73.6% Re-Rating:** Even granting Estée Lauder full credit for delivering management's November 4, 2026 Shanghai Capital Markets Day Fiscal 2030 Ambition (4.9% 5-year revenue CAGR, 77.3% GAAP gross margin, 17.6% FY31E GAAP operating margin, and 28.5%–29.0% terminal tax rate), our Base Case Perpetuity DCF (10.32% gross-cap WACC, 2.75% terminal growth, SBC strictly expensed) yields **$72.88/share** (-36.6%). Blending DCF (50% weight) with 10-peer FY2028E EV/EBITDA ($128.28 at 15.2x, 30% weight) and Forward P/E ($96.82 at 21.8x, 20% weight) produces our **$94.00** target. Notably, even our **Bull Case ($117.00)**—assuming 7.1% revenue CAGR and 20.0% operating margins—offers just +1.8% upside from spot.",
        "**Pillar 2 — PRGP Delivers Real Cost Cuts, But Digital Reinvestment Caps Flow-Through:** Management finalized PRGP approvals through June 30, 2026 totaling **$1,748M in cumulative pre-tax restructuring charges** and approximately **10,000 net position reductions**, targeting **$1,200M in annualized gross savings** by FY2028 (FY2026 Form 10-K Note 7). Q1 FY2027 already validated early momentum (adjusted operating margin +480 bps YoY to 12.1%; GAAP operating margin 11.0%). Yet sustaining mid-single-digit top-line growth on Amazon Premium Beauty (13 brands across 17 markets), TikTok Shop (15 brands across 11 markets), and Sephora requires sustained +7%–8% annual increases in consumer-facing marketing investments—constraining net flow-through relative to peak FY2022 profitability (17.9% GAAP margin).",
        "**Pillar 3 — Structural Concentration in China & Asian Travel Retail Remains Acute:** On a customer-destination basis, **Mainland China represents 26.1% ($3,930M)** of FY2026 net sales (Note 23), while Asia/Pacific (which now houses Global Travel Retail) accounts for another 24.9% of regional revenue. Although Q1 FY2027 marked a welcome inflection (+9% organic in Mainland China, +10% in Asia/Pacific) and top-5 C-Beauty rivals decelerated sharply (+2.1% in 1H CY26), Chinese discretionary spending and U.S.–China bilateral tariff regimes remain highly volatile.",
        "**Pillar 4 — Elevated Tax Rate, Debt Refinancing & Dual-Class Governance Drag:** EL's adjusted effective tax rate sits at **33%–34% in FY2027E** (well above 21%–24% CPG peers), depressing net income conversion per dollar of EBITDA. Meanwhile, **$7,251M in gross financial debt** ($500M maturing March 2027, $700M May 2028, $1.3B FY2030) constrains buybacks through FY2028, trademark impairment cushions remain tight (Dr.Jart+ 4%, Too Faced 13%, TOM FORD 19%), and **~82% Lauder family Class B voting control** eliminates hostile M&A floor support.",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, symbol="■")

    add_chart(
        doc, "chart_07_prgp_restructuring_savings.png",
        "Figure 7 — PRGP Approved Pre-Tax Restructuring Charges ($1,748M) vs. $1,200M Annualized Gross Savings",
        "EL FY2026 Form 10-K Note 7 & Item 7 MD&A (filed 2026-08-19)."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM PROSE FROM TASK 1 RESEARCH DOCUMENT)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, STRATEGY, INDUSTRY & COMPETITIVE ANALYSIS")
    res_raw = RESEARCH_MD.read_text(encoding="utf-8")
    # Strip top header block before "## 1. COMPANY OVERVIEW" and strip Section 10 Data Sources (placed in Appendix A)
    s_idx = res_raw.find("## 1. COMPANY OVERVIEW")
    e_idx = res_raw.find("## 10. DATA SOURCES")
    res_body = res_raw[s_idx:e_idx].strip() if (s_idx != -1 and e_idx != -1) else res_raw
    # Demote Task 1 "## N." to "### 2.N" so TOC hierarchy stays super clean!
    res_body = re.sub(r"^## (\d+)\.\s+", r"### 2.\1 ", res_body, flags=re.MULTILINE)
    # Insert inline charts right after key Company 101 sub-sections!
    sections_t1 = re.split(r"(?=^### 2\.\d )", res_body, flags=re.MULTILINE)
    t1_chart_map = {
        "2.2 COMPANY HISTORY": [("chart_06_company_milestones_timeline.png", "Figure 6 — Estée Lauder 80-Year Corporate & Turnaround Milestones (1946–2026)", "EL FY2026 Form 10-K & Nov 4, 2026 Capital Markets Day Form 8-K.")],
        "2.3 MANAGEMENT TEAM": [("chart_20_governance_dual_class_voting.png", "Figure 20 — Dual-Class Equity Ownership vs. Lauder Family (~82%) Voting Control", "EL Q1 FY2027 Form 10-Q (Oct 26, 2026) & 2026 DEF 14A (filed 2026-09-30).")],
        "2.4 PRODUCTS & SERVICES": [("chart_05_segment_operating_profitability.png", "Figure 5 — Product Category Operating Margin Inflection (FY2024A–Q1 FY2027A)", "EL FY2026 Form 10-K Note 23 & Q1 FY2027 Form 8-K.")],
        "2.5 CUSTOMERS & GO-TO-MARKET": [("chart_16_travel_retail_market_structure.png", "Figure 16 — Global Travel Retail Prestige Beauty ($30B) East vs. West Structure", "Generation Research CY2025 via EL Capital Markets Day Exhibit 99.10 (2026-11-04).")],
        "2.6 INDUSTRY OVERVIEW": [("chart_15_china_prestige_market_and_cbeauty.png", "Figure 15 — Mainland China Prestige Beauty Market Runway & C-Beauty Growth Normalization", "Euromonitor & Top-5 C-Beauty Reports via EL Capital Markets Day Exhibit 99.4 (2026-11-04).")],
    }
    for chunk in sections_t1:
        if not chunk.strip():
            continue
        render_md_section(doc, chunk)
        first_line = chunk.splitlines()[0]
        for k, clist in t1_chart_map.items():
            if k in first_line.upper():
                for fn, cap, src in clist:
                    add_chart(doc, fn, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING")
    add_body(
        doc,
        "Our integrated 3-statement financial model spans **five audited fiscal years (FY2022A–FY2026A)**, an **LTM Q1 FY2027 actual stub** "
        "(incorporating Q1 FY2027 ended September 30, 2026), and **five explicit forecast years (FY2027E–FY2031E)** across Bear, Base, and Bull scenarios "
        "controlled via a single workbook `Case` switch (`EL_Financial_Model_2026-11-30.xlsx`). Every historical metric reconciles to SEC EDGAR XBRL filings "
        "with zero variance, and every projected Balance Sheet balances (`0.00`) with exact Cash Flow tie-out (`0.00`) across all three scenarios."
    )

    # 3.1 Revenue Build & Segment Projections
    add_h2(doc, "3.1 Consolidated Revenue & Product / Geographic Build [ASSUMPTION]")
    add_body(
        doc,
        "In our **Base Case**, consolidated net sales grow from **$15,049M in FY2026A** to **$15,913M in FY2027E (+5.7% YoY)**—squarely at the midpoint "
        "of management's raised 5.0%–6.5% reported (4.0%–5.5% organic + ~1% FX) FY2027 guidance—and compound at a **4.9% 5-year CAGR to $19,118M by FY2031E**. "
        "By product category, **Fragrance** leads growth (+14.0% FY27E tapering to +6.5% FY31E; rising from 18.5% to 23.2% of mix), **Skin Care** compounds at "
        "~4.5% annually on La Mer, Estée Lauder, and The Ordinary innovation, **Makeup** recovers modestly (+2.5%–3.2%) on M·A·C's Sephora/Kohl's rollout, "
        "and **Hair Care** stabilizes (+0.5%–2.2%). Geographically, **Mainland China** (+8.5% FY27E → +5.0% FY31E) and **Asia/Pacific incl. Travel Retail** "
        "(+7.5% → +4.5%) outpace **EUKEM** (+4.8% → +3.8%) and **The Americas** (+2.5%–3.5% implied)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales Trajectory & YoY Growth (FY2022A–FY2031E)", "EL FY24 & FY26 10-Ks; Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Product Category (FY2022A–FY2031E, Stacked Area)", "EL 10-K Segment Notes; Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Reorganized 4-Region Geography (FY2024A–FY2031E)", "EL FY26 10-K Note 14; Base Case Model [ASSUMPTION].")

    # Revenue Model Table (FY24A, FY25A, FY26A, LTM, FY27E..FY31E)
    r_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    r_hdrs = ["Revenue Model ($M)", "FY24A", "FY25A", "FY26A", "LTM Q1", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    r_rows = [
        ["Skin Care"] + [fmt_usd(ws_rev.cell(6, c).value) for c in r_cols],
        ["Makeup"] + [fmt_usd(ws_rev.cell(7, c).value) for c in r_cols],
        ["Fragrance"] + [fmt_usd(ws_rev.cell(8, c).value) for c in r_cols],
        ["Hair Care"] + [fmt_usd(ws_rev.cell(9, c).value) for c in r_cols],
        ["Other (incl. TF Royalties)"] + [fmt_usd(ws_rev.cell(10, c).value) for c in r_cols],
        ["Restructuring Returns"] + [fmt_usd(ws_rev.cell(12, c).value) for c in r_cols],
        ["Total Net Sales (Product)"] + [fmt_usd(ws_rev.cell(13, c).value) for c in r_cols],
        ["The Americas"] + [fmt_usd(ws_rev.cell(27, c).value) for c in r_cols],
        ["EUKEM"] + [fmt_usd(ws_rev.cell(24, c).value) for c in r_cols],
        ["Asia/Pacific (incl. TR)"] + [fmt_usd(ws_rev.cell(25, c).value) for c in r_cols],
        ["Mainland China"] + [fmt_usd(ws_rev.cell(26, c).value) for c in r_cols],
        ["Total Net Sales (Geography)"] + [fmt_usd(ws_rev.cell(29, c).value) for c in r_cols],
    ]
    add_styled_table(doc, r_hdrs, r_rows, font_size=7.2, bold_rows={6, 11}, highlight_last=True)

    # 3.2 Margin Rebuild, PRGP & Full Income Statement
    add_h2(doc, "3.2 Gross Margin Rebuild, PRGP Operating Leverage & P&L Trajectory [ASSUMPTION]")
    add_body(
        doc,
        "Following the 400 bps gross margin collapse to 71.7% in FY2024A, zero-waste supply chain initiatives, lower obsolescence, and strategic pricing "
        "have already lifted GAAP gross margin to **75.5% in FY2026A** and **75.7% in Q1 FY2027A**. Our Base Case models steady expansion to **76.0% in "
        "FY2027E** and **77.2%–77.3% by FY2030E–FY2031E**, squarely inside management's 76%–78% Capital Markets Day range. On operating expenses, SG&A "
        "(inclusive of D&A and Stock-Based Compensation) declines by 460 bps from **64.4% of revenue in FY2026A** to **59.7% by FY2031E** as the $1,200M "
        "gross PRGP savings (10,000 headcount reduction) flow through full-year FY2028, partially offset by +7%–8% consumer-facing reinvestment. GAAP "
        "restructuring charges taper from $813M (FY26A) to **$220M in FY27E**, **$45M in FY28E** (exact CMD guidance of $40M–$50M), and **$0M thereafter**—causing "
        "GAAP and Adjusted operating margins to converge at **16.4% (FY29E), 17.2% (FY30E), and 17.6% (FY31E)**."
    )
    add_chart(doc, "chart_08_gross_margin_rebuild.png", "Figure 8 — Gross Margin Rebuild vs. Management's 76%–78% FY2030 Target Band", "EL 10-Ks, Nov 4, 2026 CMD Exhibit 99.2; Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_09_gaap_vs_adjusted_operating_margin.png", "Figure 9 — GAAP vs. Non-GAAP Adjusted Operating Margin Convergence", "EL 10-Ks, 8-K Non-GAAP Reconciliations; Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_10_sga_and_cost_structure.png", "Figure 10 — Cost Structure Evolution & PRGP De-Layering (% of Net Sales)", "EL 10-Ks & Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_margin.png", "Figure 11 — GAAP & Adjusted EBITDA ($M) and Margin Expansion (FY2022A–FY2031E)", "EL 10-Ks & Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_12_eps_trajectory_gaap_vs_adj.png", "Figure 12 — GAAP vs. Non-GAAP Adjusted Diluted EPS & FY2027 Guidance Range", "EL 10-Ks, Q1 FY27 8-K Guidance; Base Case Model [ASSUMPTION].")

    # Full Income Statement Table (FY24A..FY31E)
    is_rows = [
        ["Net Sales"] + [fmt_usd(ws_is.cell(6, c).value) for c in r_cols],
        ["Cost of Sales"] + [fmt_usd(ws_is.cell(8, c).value) for c in r_cols],
        ["Gross Profit"] + [fmt_usd(ws_is.cell(9, c).value) for c in r_cols],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in r_cols],
        ["SG&A (incl. D&A & SBC)"] + [fmt_usd(ws_is.cell(11, c).value) for c in r_cols],
        ["Restructuring Charges"] + [fmt_usd(ws_is.cell(13, c).value) for c in r_cols],
        ["Impairments & Litigation"] + [fmt_usd((ws_is.cell(14, c).value or 0) + (ws_is.cell(15, c).value or 0)) for c in r_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_usd(ws_is.cell(17, c).value) for c in r_cols],
        ["GAAP Operating Margin %"] + [fmt_pct(ws_is.cell(18, c).value) for c in r_cols],
        ["Net Interest & Benefit Cost"] + [fmt_usd(-(ws_is.cell(19, c).value or 0) + (ws_is.cell(20, c).value or 0) - (ws_is.cell(21, c).value or 0)) for c in r_cols],
        ["Income Tax Provision"] + [fmt_usd(ws_is.cell(23, c).value) for c in r_cols],
        ["GAAP Net Income (Attr. EL)"] + [fmt_usd(ws_is.cell(27, c).value) for c in r_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(32, c).value) for c in r_cols],
        ["Adjusted Operating Income"] + [fmt_usd(ws_is.cell(36, c).value) for c in r_cols],
        ["Adjusted Operating Margin %"] + [fmt_pct(ws_is.cell(37, c).value) for c in r_cols],
        ["Adjusted EBITDA (Incl. SBC)"] + [fmt_usd(ws_is.cell(41, c).value) for c in r_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in r_cols],
    ]
    add_styled_table(doc, ["Income Statement ($M)"] + r_hdrs[1:], is_rows, font_size=7.1, bold_rows={0, 2, 7, 11, 13, 15}, highlight_last=True)

    # 3.3 Cash Flow, Working Capital & Balance Sheet Deleveraging
    add_h2(doc, "3.3 Cash Flow Generation, Working Capital & Balance Sheet Deleveraging [ASSUMPTION]")
    add_body(
        doc,
        "Free cash flow quality is a centerpiece of CFO Akhil Shrivastava's turnaround. After slashing inventories by nearly $1.0B from their FY2023 peak "
        "($2,979M) to $1,999M at FY2026 year-end, EL cut CapEx from >$1.0B (FY22–FY23) down to **$457M in FY2026A** (guided to ~4.0% of sales, or $637M, "
        "in FY2027E to fund Shopify, digital commerce, and retail upgrades, then moderating to 3.5% by FY31E). With the October 2024 dividend reset reducing "
        "annual cash dividends from $947M to ~$508M ($1.40/sh), EL generates **$11.6B in cumulative Levered FCF across FY2027E–FY2031E**—enabling full cash "
        "retirement of its **$500M March 2027**, **$700M May 2028**, **$650M December 2029**, and **$565M March 2031** Senior Notes, lowering Gross Debt "
        "from **$7,306M (FY26A)** to **$4,891M (FY31E)** and driving Net Financial Debt to a net-cash position by FY2029E–FY2030E."
    )
    add_chart(doc, "chart_13_cash_flow_and_fcf_conversion.png", "Figure 13 — Operating Cash Flow, CapEx Optimization & Levered Free Cash Flow", "EL 10-Ks & Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_17_working_capital_and_inventory.png", "Figure 17 — Inventory Destocking & Working Capital Cycle (DSO / DIO / DPO)", "EL 10-Ks & Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_18_debt_maturity_and_deleveraging.png", "Figure 18 — Senior Notes Maturity Schedule (Note 11) & Deleveraging Trajectory", "EL FY26 10-K Note 11 & Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_19_capital_allocation_dividend_reset.png", "Figure 19 — Capital Allocation Reset: CapEx, Dividends & Buyback Discipline", "EL 10-Ks & Base Case Model [ASSUMPTION].")

    # Summary CF & BS Table
    cfbs_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_usd(ws_cf.cell(15, c).value) for c in r_cols],
        ["Capital Expenditures"] + [fmt_usd(ws_cf.cell(18, c).value) for c in r_cols],
        ["Levered Free Cash Flow"] + [fmt_usd(ws_cf.cell(21, c).value) for c in r_cols],
        ["Dividends Paid"] + [fmt_usd(ws_cf.cell(25, c).value) for c in r_cols],
        ["Share Repurchases"] + [fmt_usd(ws_cf.cell(26, c).value) for c in r_cols],
        ["Cash & Equivalents (BS)"] + [fmt_usd(ws_bs.cell(6, c).value) for c in r_cols],
        ["Total Gross Financial Debt"] + [fmt_usd(ws_bs.cell(32, c).value) for c in r_cols],
        ["Net Financial Debt"] + [fmt_usd(ws_bs.cell(43, c).value) for c in r_cols],
        ["Gross Debt / Adj. EBITDA"] + [f"{ws_bs.cell(44, c).value:.1f}x" for c in r_cols],
        ["Total Stockholders' Equity"] + [fmt_usd(ws_bs.cell(38, c).value) for c in r_cols],
        ["Balance Sheet Check (= 0.0)"] + [f"{ws_bs.cell(40, c).value:.1f}" for c in r_cols],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + r_hdrs[1:], cfbs_rows, font_size=7.1, bold_rows={0, 2, 6, 7}, highlight_last=True)

    # 3.4 Bear / Base / Bull Scenario Analysis
    add_h2(doc, "3.4 Bear, Base & Bull Scenario Analysis [ASSUMPTION]")
    add_body(
        doc,
        "To stress-test turnaround dispersion, our `Scenarios` tab drives all three statements and DCF valuation dynamically across three regimes: "
        "**Bear Case (25% probability, $69.00 target, -40.0%)** assumes renewed China macro drag and heightened digital promotional intensity stall revenue "
        "at a 2.6% 5Y CAGR and cap FY31E EBIT margin at 14.2%; **Base Case (50% probability, $94.00 target, -18.2%)** tracks management's FY30 ambition "
        "(4.9% CAGR, 17.6% FY31E EBIT margin); **Bull Case (25% probability, $117.00 target, +1.8%)** models +7.1% revenue CAGR and 20.0% FY31E EBIT margin "
        "on luxury fragrance hypergrowth and rapid China/Travel Retail restocking. Crucially, the probability-weighted expected value (**$93.49**) aligns "
        "within 0.8% of our **$94.00** headline price target."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png", "Figure 14 — Bear, Base & Bull Revenue & Operating Margin Trajectories (FY2026A–FY2031E)", "EL_Financial_Model_2026-11-30.xlsx (Scenarios Cases 1, 2, 3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 + CHARTS 28-32)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    val_raw = VAL_MD.read_text(encoding="utf-8")
    vs_idx = val_raw.find("## 1. EXECUTIVE VALUATION SUMMARY")
    val_body = val_raw[vs_idx:].strip() if vs_idx != -1 else val_raw
    val_body = re.sub(r"^## (\d+)\.\s+", r"### 4.\1 ", val_body, flags=re.MULTILINE)

    val_chunks = re.split(r"(?=^### 4\.\d )", val_body, flags=re.MULTILINE)
    val_chart_map = {
        "4.1 EXECUTIVE VALUATION": [("chart_32_valuation_football_field.png", "Figure 25 — Valuation Football Field: DCF, Comps & Bear/Base/Bull Ranges", "EL_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab); Spot $114.94 (2026-11-30).")],
        "4.3 DISCOUNTED CASH FLOW": [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 22 — Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($M)", "EL_Financial_Model_2026-11-30.xlsx (DCF Tab; WACC 10.32%, g 2.75%, SBC Expensed)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — DCF Perpetuity 5×5 Sensitivity Heatmap (WACC × Terminal Growth)", "EL_Financial_Model_2026-11-30.xlsx (DCF Tab Live SUMPRODUCT Matrix)."),
        ],
        "4.4 COMPARABLE COMPANY": [
            ("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 23 — Relative Valuation Map: EBITDA Margin vs. EV/LTM EBITDA (10 Global Peers)", "Yahoo Finance (yfinance) 2026-11-30; Model Comparable Companies Tab."),
            ("chart_31_peer_multiples_comparison.png", "Figure 24 — Global Peer Multiples Comparison: EV/LTM EBITDA & Forward P/E", "Yahoo Finance (yfinance) 2026-11-30; EL reflects FY27E Adj. EPS ($3.43)."),
        ],
    }
    for chunk in val_chunks:
        if not chunk.strip():
            continue
        render_md_section(doc, chunk)
        first_line = chunk.splitlines()[0]
        for k, clist in val_chart_map.items():
            if k in first_line.upper():
                for fn, cap, src in clist:
                    add_chart(doc, fn, cap, src)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & PRIMARY REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: DATA SOURCES & PRIMARY REFERENCES")
    add_body(doc, "All historical financial statements, segment disclosures, restructuring charges, debt schedules, and governance figures in this draft report were extracted directly from primary SEC EDGAR filings for The Estée Lauder Companies Inc. (CIK 0001001250), supplemented by live market data fetched via Yahoo Finance on November 30, 2026.")

    links = [
        ("FY2026 Form 10-K (Year Ended June 30, 2026, filed August 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000041/el-20260630.htm"),
        ("Q1 FY2027 Form 10-Q (Quarter Ended September 30, 2026, filed November 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000060/el-20260930.htm"),
        ("Q1 FY2027 Earnings Release — Form 8-K Exhibit 99.1 (filed November 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000057/fy2027q1exhibit991.htm"),
        ("Capital Markets Experience: China Ecosystem Immersion & FY2030 Ambition — Form 8-K (filed November 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000066/el-20261104.htm"),
        ("2026 Definitive Proxy Statement — Form DEF 14A (filed September 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000110465926112176/tm2623505-1_def14a.htm"),
        ("2026 Annual Meeting Voting Results — Form 8-K (filed November 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000069/el-20261117.htm"),
        ("Q4 & Full-Year FY2026 Earnings Release — Form 8-K Exhibit 99.1 (filed August 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125026000038/elq4fy2026exhibit991.htm"),
        ("FY2024 Form 10-K (FY2022–FY2024 Audited Financials, filed August 19, 2024)", "https://www.sec.gov/Archives/edgar/data/1001250/000100125024000116/el-20240630.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001001250, accessed November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001001250.json"),
    ]
    for title, url in links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3.0)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, title, url)

    add_body(
        doc,
        "Market prices, 52-week ranges, 5-year monthly betas, 10-year US Treasury yields (^TNX), FX spot rates (EUR/USD 1.0894, JPY/USD 0.006265), "
        "and peer financial metrics for OR.PA, MC.PA, ELF, COTY, ULTA, BEI.DE, 4911.T, PG, UL, and CL were retrieved programmatically via Yahoo Finance "
        "(yfinance) as of November 30, 2026 close. Industry market sizing (China Prestige Beauty, Travel Retail East/West, C-Beauty peer growth) reflects "
        "Euromonitor International, Beauté Research, Kantar, and Generation Research figures furnished by The Estée Lauder Companies in its November 4, 2026 Form 8-K."
    )

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(
        doc,
        "**DRAFT STATUS & NO INVESTMENT ADVICE:** This document is strictly a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. "
        "It has been prepared solely as an internal equity research work product for review, verification, and sign-off by a qualified human research analyst. "
        "Nothing contained herein constitutes personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security, including "
        "shares of The Estée Lauder Companies Inc. (NYSE: EL), nor should it be distributed externally or relied upon for trading decisions."
    )
    add_body(
        doc,
        "**METHODOLOGY, ASSUMPTIONS & GAAP / NON-GAAP SEPARATION:** Forward-looking financial estimates, scenario probabilities, WACC parameters, and "
        "valuation multiples are explicitly tagged [ASSUMPTION] throughout the accompanying model and narrative; unverified qualitative gaps are labeled "
        "[UNSOURCED]. Primary consolidated financial statements and DCF Unlevered Free Cash Flows are presented on a US GAAP basis with **Stock-Based "
        "Compensation strictly retained as an economic expense** (never added back to UFCF). Non-GAAP Adjusted Operating Income, Adjusted EBITDA, and "
        "Adjusted Diluted EPS (excluding PRGP restructuring, goodwill/intangible impairments, and litigation settlements) are presented separately and "
        "reconciled explicitly against primary GAAP figures. ASC 842 operating lease liabilities ($1,949M as of Q1 FY2027) are excluded from Gross Debt "
        "in WACC and the EV-to-Equity bridge because operating lease rent is fully expensed in GAAP EBIT and UFCF."
    )
    add_body(
        doc,
        "**RATING SCALE DEFINITIONS:** Buy = 12-month expected price return >= +15.0%; Hold = 12-month expected price return between -10.0% and +15.0%; "
        "Sell = 12-month expected price return <= -10.0%. Based on our $94.00 12-month Price Target versus the $114.94 closing price on November 30, 2026 "
        "(-18.2% implied return), this draft assigns a **Sell** rating."
    )

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING HUMAN SIGN-OFF"],
        ["Supervisory / Compliance Review", "[SUPERVISORY ANALYST — REVIEW REQUIRED]", "Status: PENDING"],
        ["Valuation Anchor Date", "November 30, 2026 (NYSE Close: $114.94)", "Model QA: recalc_xlsx + validate_dcf + verify_coverage PASS"],
    ]
    add_styled_table(doc, ["Review Stage", "Assigned Reviewer", "Verification Status"], sign_rows, font_size=8.3, align_right_from=3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
