#!/usr/bin/env python3
"""
Task 5: Assemble the institutional Initiating Coverage DOCX report for
Elevance Health, Inc. (NYSE: ELV) directly from:
  - Audited Excel model (ELV_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 1 Company Research Document (ELV_Research_Document_2026-11-30.md)
  - Task 3 Valuation Analysis (ELV_Valuation_Analysis_2026-11-30.md)
  - Task 4 300 DPI PNG Charts (20 charts in reports/charts/)

Produces zero raw markdown tokens, clean institutional Calibri typography,
Page 1 tear sheet, dense layout, and mandatory Disclosures & References appendices.
"""

from __future__ import annotations

import json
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

ROOT = Path("research/companies/ELV")
MODEL_PATH = ROOT / "models/ELV_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data/model_snapshot.json"
RES_MD = ROOT / "reports/ELV_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/ELV_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/ELV_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)
RGB_RED = RGBColor(0xA6, 0x1C, 0x1C)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Elevance Health, Inc. (NYSE: ELV)   |   Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.5)
    r1.font.color.rgb = RGB_MUTED
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    p._p.append(fld)


def clean_md_inline(text: str) -> str:
    """Strip markdown escaping & links cleanly so zero raw markdown tokens remain."""
    text = text.replace("\\$", "$")
    # Convert [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    # Strip backticks
    text = text.replace("`", "")
    # Clean stray > blockquote prefix
    text = re.sub(r"^>\s*", "", text)
    return text.strip()


def add_rich_paragraph(doc: Document, text: str, *, font_size=9.5, space_after=4, space_before=0,
                       bold_all=False, italic_all=False, color=RGB_DARK, left_indent=None, keep_with_next=False):
    """Render **bold** and *italic* spans cleanly without leaving raw asterisks."""
    cleaned = clean_md_inline(text)
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    p.paragraph_format.keep_with_next = keep_with_next
    if left_indent is not None:
        p.paragraph_format.left_indent = Inches(left_indent)

    # Parse **bold** tokens first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*)", cleaned)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.italic = italic_all
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = color
        else:
            sub_toks = re.split(r"(\*[^*]+\*)", tok)
            for st in sub_toks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.bold = bold_all
                    r.italic = True
                else:
                    r = p.add_run(st.replace("*", ""))
                    r.bold = bold_all
                    r.italic = italic_all
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = color
    return p


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    title = clean_md_inline(title).replace("**", "").replace("*", "")
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title.upper())
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(12)
        r.font.color.rgb = RGB_NAVY
    else:
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(title)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.color.rgb = RGB_BLUE


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None, font_size: float = 8.0,
                     bold_rows: set[int] | None = None, right_align_from: int = 1) -> None:
    bold_rows = bold_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_inline(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        is_b = i in bold_rows
        bg = TOTAL_HEX if is_b else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(clean_md_inline(str(val)))
            r.bold = is_b or (j == 0 and is_b)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_b else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, fig_num: int, caption: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(9)
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.italic = True
    r2.font.name = "Calibri"
    r2.font.size = Pt(9)
    r2.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document into ## Section Title -> list of body lines."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in lines:
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], skip_tables: bool = False) -> None:
    """Render prose, ### subheadings, bullets, and markdown tables cleanly into DOCX."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_section_heading(doc, clean_md_inline(ln[4:]), level=2)
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                hdr = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                for r_idx, tln in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tln.strip("|").split("|")]
                    if len(cells) == len(hdr):
                        if any(c.startswith("**") for c in cells):
                            b_rows.add(len(body))
                        body.append([c.replace("**", "").replace("*", "") for c in cells])
                add_styled_table(doc, [h.replace("**", "") for h in hdr], body, font_size=7.6, bold_rows=b_rows)
            continue
        # Bullet or numbered list item
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            bullet_txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            prefix = "■  " if ln.startswith("- ") else (re.match(r"^(\d+\.)\s+", ln).group(1) + "  ")
            add_rich_paragraph(doc, prefix + bullet_txt, font_size=9.2, space_after=3, left_indent=0.18)
            i += 1
            continue
        # Blockquote / callout
        if ln.startswith(">"):
            add_rich_paragraph(doc, ln[1:].strip(), font_size=8.8, space_after=4, italic_all=True, color=RGB_NAVY, left_indent=0.18)
            i += 1
            continue
        # Standard paragraph
        add_rich_paragraph(doc, ln, font_size=9.3, space_after=4)
        i += 1


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    with open(SNAP_PATH) as f:
        snap = json.load(f)

    res_secs = parse_md_sections(RES_MD)
    val_secs = parse_md_sections(VAL_MD)

    doc = Document()
    # Page setup: Letter, 0.65" margins -> 7.2" printable width
    for s in doc.sections:
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)
        s.top_margin = Inches(0.55)
        s.bottom_margin = Inches(0.55)
        s.left_margin = Inches(0.65)
        s.right_margin = Inches(0.65)
        add_page_number_footer(s)

    # Normal style defaults
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft warning banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_d = t_draft.rows[0].cells[0]
    shade_cell(c_d, WARN_HEX)
    set_cell_margins(c_d, top=35, bottom=35, left=80, right=80)
    p_d = c_d.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_before = Pt(0)
    p_d.paragraph_format.space_after = Pt(0)
    r_d = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Sign-Off: [ANALYST NAME — REVIEW REQUIRED]")
    r_d.bold = True
    r_d.font.name = "Calibri"
    r_d.font.size = Pt(8.5)
    r_d.font.color.rgb = RGB_RED

    # Main Navy Masthead
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hdr.rows[0].cells
    c_l.width = Inches(4.8)
    c_r.width = Inches(2.4)
    shade_cell(c_l, NAVY_HEX)
    shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_r, top=80, bottom=80, left=60, right=100)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  U.S. HEALTHCARE — MANAGED CARE\n")
    rl1.bold = True
    rl1.font.size = Pt(8.5)
    rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Elevance Health, Inc. (NYSE: ELV)\n")
    rl2.bold = True
    rl2.font.size = Pt(17)
    rl2.font.color.rgb = RGB_WHITE
    rl3 = pl.add_run("Trough Medicaid/MA Inflection + Carelon Flywheel at 12.1x FY27E Adj. EPS")
    rl3.italic = True
    rl3.font.size = Pt(9.5)
    rl3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0)
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: BUY\n")
    rr1.bold = True
    rr1.font.size = Pt(15)
    rr1.font.color.rgb = RGBColor(0xA9, 0xD1, 0x8E)
    rr2 = pr.add_run("12M Target Price: $513.00\n")
    rr2.bold = True
    rr2.font.size = Pt(11.5)
    rr2.font.color.rgb = RGB_WHITE
    rr3 = pr.add_run("Current Price: $393.22 (2026-11-27)\nImplied Return: +30.5% (+32.2% Total)\nReport Date: 2026-11-30")
    rr3.font.size = Pt(8.3)
    rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Key Market Data Strip
    t_mkt = doc.add_table(rows=2, cols=6)
    t_mkt.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_mkt, "BFBFBF")
    mkt_labels = ["52-Week Range", "Diluted Shares (TSM)", "Diluted Market Cap", "Parent-Adj. EV*", "FY26E / FY27E Adj. P/E", "Fwd Div. Yield / Debt-Cap"]
    mkt_vals = ["$274.84 – $450.69", "217.37M", "$85,473M ($85.5B)", "$113,927M ($113.9B)", "13.5x / 12.1x", "1.75% ($6.88) / 40.7%"]
    for j in range(6):
        c0 = t_mkt.rows[0].cells[j]
        c1 = t_mkt.rows[1].cells[j]
        shade_cell(c0, SUBHDR_HEX)
        shade_cell(c1, "FFFFFF")
        set_cell_margins(c0, top=30, bottom=30, left=35, right=35)
        set_cell_margins(c1, top=35, bottom=35, left=35, right=35)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(mkt_labels[j])
        r0.bold = True
        r0.font.size = Pt(7.5)
        r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(mkt_vals[j])
        r1.bold = True
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = RGB_DARK

    # Page 1 Quantified Thesis Bullets
    p_lead = doc.add_paragraph()
    p_lead.paragraph_format.space_before = Pt(5)
    p_lead.paragraph_format.space_after = Pt(2)
    rl = p_lead.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    rl.bold = True
    rl.font.size = Pt(9.5)
    rl.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Initiating with BUY & $513.00 12M Target (+30.5% Price Return / +32.2% Total Return):** At 12.1x FY2027E Adjusted EPS ($32.43) vs. UNH (15.0x) and 8-peer median (15.5x), the market prices trough 2026 Medicaid/MA margins as permanent. Blended valuation (40% DCF Perp $592.25, 20% DCF Exit $484.02, 30% Fwd P/E $453.98, 10% Fwd EV/EBITDA $430.87; WACC 7.85%, g 2.50%) implies +30.5% upside with 5:1 bull/bear asymmetry ($736 Bull vs. $324 Bear).",
        "**2H 2026 Cyclical Inflection Confirmed:** Management raised FY2026 Adjusted EPS guidance by +$3.50/sh over the year to >= $29.00 (GAAP >= $22.00; reaffirmed Nov 10, 2026 8-K) despite absorbing a $935M CMS Notice accrual closed on July 13, 2026 with zero sanctions. Q3 2026 BER improved -70 bps YoY to 90.6% and 9M 2026 CFO surged +78.6% YoY to $7,512M.",
        "**Exclusive 14-State BCBS Moat + Scaling Carelon Flywheel:** 61.5% of Elevance's 44.88M medical members sit in capital-light Commercial Fee-Based ASO/BlueCard (+2.2% YoY). CarelonRx ($45.1B LTM) and Carelon Services ($30.1B LTM, +57.7% in FY25 via CareBridge/Paragon) now contribute ~45% of operating segment profit.",
        "**Institutional MCO Balance Sheet & Capital Return Rigor:** Deducting strictly Parent Unrestricted Cash ($2,416M per Q3 26 10-Q p.51; excluding $48.15B regulated subsidiary float) against $30,757M Gross Debt yields 40.7% Debt-to-Capital (vs. 60% covenant), supporting $5.01B remaining buybacks and a $6.88/sh annual dividend.",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, "■  " + b, font_size=8.2, space_after=2.0, left_indent=0.1)

    # Page 1 Figure 1 (compact so Page 1 tear sheet + full summary table + footnote fit cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_performance_vs_sp500.png", 1, "ELV 2-Year Stock Performance vs. S&P 500 & $513.00 12M Price Target", width_in=4.55)

    # Page 1 Compact Financial Summary Table (directly from Excel!)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    fin_hdr = ["Financial Summary ($M, except EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    c_idx = [2, 3, 4, 6, 7, 8, 9, 10]
    def xl_row(ws, r, fmt):
        vals = []
        for c in c_idx:
            v = ws.cell(r, c).value
            if fmt == "usd":
                vals.append(f"{v:,.0f}")
            elif fmt == "pct":
                vals.append(f"{v*100:.1f}%")
            elif fmt == "eps":
                vals.append(f"${v:.2f}")
        return vals

    fin_rows = [
        ["Total Revenues (GAAP)"] + xl_row(ws_is, 13, "usd"),
        ["Benefit Expense Ratio (BER %)"] + xl_row(ws_is, 17, "pct"),
        ["Operating Income (Operating Gain)"] + xl_row(ws_is, 21, "usd"),
        ["Core EBITDA (incl. Float Inv. Inc.)"] + xl_row(ws_is, 49, "usd"),
        ["GAAP Diluted EPS ($)"] + xl_row(ws_is, 36, "eps"),
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + xl_row(ws_is, 44, "eps"),
        ["Free Cash Flow (CFO − CapEx)"] + xl_row(ws_cf, 33, "usd"),
    ]
    add_styled_table(doc, fin_hdr, fin_rows, font_size=7.2, bold_rows={0, 5}, right_align_from=1)
    add_rich_paragraph(
        doc,
        "*Parent-Adj. EV = Diluted Market Cap ($85,473M) + Gross Debt ($30,757M) + NCI ($113M) − Parent Unrestricted Cash ($2,416M; excludes $48,149M regulated insurance float). Forward estimates FY26E–FY30E [ASSUMPTION].",
        font_size=7.2, space_after=0, italic_all=True, color=RGB_MUTED
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: COMPANY OVERVIEW (Task 1 Verbatim + Charts 3, 4, 5)
    # =========================================================================
    fig_num = 2
    add_section_heading(doc, "1. Company Overview & Business Architecture", level=1)
    render_md_lines(doc, res_secs.get("1. Company Overview", []))
    add_chart(doc, "chart_03_revenue_by_segment_stacked_area.png", fig_num, "Reportable Segment Gross Operating Revenue & Consolidated Net Revenue (FY23A–FY30E)")
    fig_num += 1
    add_chart(doc, "chart_04_health_benefits_mix_stacked_bar.png", fig_num, "Health Benefits Operating Revenue by Payer Line (>99% U.S. & Puerto Rico)")
    fig_num += 1
    add_chart(doc, "chart_05_medical_membership_mix.png", fig_num, "Medical Membership Mix — 61.5% Commercial Fee-Based Stability (FY23A–FY30E)")
    fig_num += 1

    # =========================================================================
    # SECTION 2: COMPANY HISTORY (Task 1 Verbatim)
    # =========================================================================
    add_section_heading(doc, "2. Company History & Strategic Transformation", level=1)
    render_md_lines(doc, res_secs.get("2. Company History", []))

    # =========================================================================
    # SECTION 3: MANAGEMENT TEAM & CORPORATE GOVERNANCE (Task 1 Verbatim)
    # =========================================================================
    add_section_heading(doc, "3. Management Team & Corporate Governance", level=1)
    render_md_lines(doc, res_secs.get("3. Management Team & Corporate Governance", []))

    # =========================================================================
    # SECTION 4: PRODUCTS, SERVICES & CARELON FLYWHEEL (+ Charts 7, 8)
    # =========================================================================
    add_section_heading(doc, "4. Products, Services & The Carelon Flywheel", level=1)
    render_md_lines(doc, res_secs.get("4. Products & Services", []))
    add_chart(doc, "chart_07_carelon_flywheel_growth.png", fig_num, "CarelonRx & Carelon Services Scaling Past $100B Gross Revenue by FY2030E")
    fig_num += 1
    add_chart(doc, "chart_08_segment_operating_gain_mix.png", fig_num, "Segment Operating Gain Mix — Carelon Contributes ~45% of Operating Segment Profit")
    fig_num += 1

    # =========================================================================
    # SECTION 5: CUSTOMERS & GO-TO-MARKET STRATEGY
    # =========================================================================
    add_section_heading(doc, "5. Customers & Go-to-Market Strategy", level=1)
    render_md_lines(doc, res_secs.get("5. Customers & Go-to-Market Strategy", []))

    # =========================================================================
    # SECTION 6: INDUSTRY OVERVIEW & COMPETITIVE LANDSCAPE (+ Charts 2, 17)
    # =========================================================================
    add_section_heading(doc, "6. Industry Overview & Regulatory Backdrop", level=1)
    render_md_lines(doc, res_secs.get("6. Industry Overview", []))

    add_section_heading(doc, "7. Competitive Landscape & Market Opportunity", level=1)
    render_md_lines(doc, res_secs.get("7. Competitive Landscape", []))
    add_chart(doc, "chart_02_relative_return_vs_peers.png", fig_num, "5-Year Indexed Equity Total Return vs. Managed Care Peers & S&P 500")
    fig_num += 1
    add_chart(doc, "chart_17_peer_forward_pe_benchmarking.png", fig_num, "Managed Care & Health Services Forward P/E Peer Benchmarking")
    fig_num += 1
    render_md_lines(doc, res_secs.get("8. Market Opportunity (TAM / SAM / SOM)", []))

    # =========================================================================
    # SECTION 8: FINANCIAL MODEL, PROJECTIONS & SCENARIO ANALYSIS (Excel Tables + Charts)
    # =========================================================================
    add_section_heading(doc, "8. Financial Model, Projections & MCO Balance Sheet Rigor", level=1)
    add_rich_paragraph(
        doc,
        "Our integrated 9-tab financial model (`ELV_Financial_Model_2026-11-30.xlsx`, 1,458 live formulas, zero balance-sheet or formula errors across Bear, Base, and Bull cases) projects Elevance Health through FY2030E starting from audited FY2023A–FY2025A actuals and LTM Q3 2026 run-rates. In FY2026E, our Base Case models Total Revenues of **$203,287M (+2.1% YoY)**, a Benefit Expense Ratio of **90.2%** (exact midpoint of management's reaffirmed November 10, 2026 guidance of 90.2% ± 50 bps), GAAP Diluted EPS of **$22.17** (vs. >= $22.00 guidance, absorbing the $935M CMS notice accrual), and Adjusted Diluted EPS of **$29.17** (vs. >= $29.00 guidance) [ASSUMPTION].",
        font_size=9.3, space_after=4
    )
    add_rich_paragraph(
        doc,
        "Over FY2026E–FY2030E, Base Case Total Revenues compound at **+5.35% annually** to **$250,388M**, driven by mid-single-digit Commercial Group/Medicaid yield growth, disciplined Medicare Advantage re-expansion after 2026's -15.5% margin exit, and **+9.5%–12.0% annual growth in Carelon Services** (CareBridge, Paragon, behavioral). Critically, we model **gradual, conservative BER normalization** of -100 bps over four years (90.2% in FY2026E to 89.2% in FY2030E — still ~200 bps higher than FY2023A's 87.0% to reflect higher government mix and OBBBA/ACA friction) alongside a structurally disciplined **10.8%–11.1% Operating Expense ratio** (reflecting Carelon's higher-OpEx clinical service mix) [ASSUMPTION]. Combined with ~$2.3B–$3.1B in annual share repurchases (~2.6% annual share shrink), Adjusted Diluted EPS compounds at **+13.6% annually from FY2026E ($29.17) to FY2030E ($48.64)**.",
        font_size=9.3, space_after=4
    )

    # Full Consolidated Income Statement Table from Excel
    add_section_heading(doc, "Consolidated Income Statement Summary ($M, except per-share)", level=2)
    is_rows_spec = [
        ("Premiums", 6, "usd", False),
        ("Product Revenue (CarelonRx Unaffiliated)", 7, "usd", False),
        ("Service Fees (ASO & Carelon)", 8, "usd", False),
        ("Subtotal: Operating Revenue", 9, "usd", True),
        ("Net Investment Income (Insurance Float)", 10, "usd", False),
        ("Total Revenues (GAAP)", 13, "usd", True),
        ("Benefit Expense", 16, "usd", False),
        ("Benefit Expense Ratio (BER %)", 17, "pct", True),
        ("Cost of Products Sold", 18, "usd", False),
        ("Operating Expense (SG&A, incl. SBC)", 19, "usd", False),
        ("Operating Income (Operating Gain)", 21, "usd", True),
        ("Interest Expense", 24, "usd", False),
        ("Amortization of Other Intangible Assets", 25, "usd", False),
        ("Income Before Income Taxes (EBT)", 27, "usd", False),
        ("Income Tax Expense", 28, "usd", False),
        ("Net Income Attributable to Elevance Health", 32, "usd", True),
        ("Core EBITDA (incl. Float Inv. Income)", 49, "usd", True),
        ("GAAP Diluted EPS ($)", 36, "eps", True),
        ("Adjusted Diluted EPS (Non-GAAP, $)", 44, "eps", True),
        ("Weighted-Average Diluted Shares (M)", 35, "sh", False),
    ]
    is_tbl_rows = []
    is_bold = set()
    for idx, (lbl, r_no, fmt, is_b) in enumerate(is_rows_spec):
        if is_b:
            is_bold.add(idx)
        vals = []
        for c in c_idx:
            v = ws_is.cell(r_no, c).value
            if fmt == "usd":
                vals.append(f"{v:,.0f}")
            elif fmt == "pct":
                vals.append(f"{v*100:.1f}%")
            elif fmt == "eps":
                vals.append(f"${v:.2f}")
            else:
                vals.append(f"{v:.1f}")
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, ["Income Statement ($M)"] + fin_hdr[1:], is_tbl_rows, font_size=7.3, bold_rows=is_bold)

    add_chart(doc, "chart_06_ber_mlr_scenario_trajectory.png", fig_num, "Benefit Expense Ratio (BER / MLR) Trajectory Across Bear, Base & Bull Cases")
    fig_num += 1
    add_chart(doc, "chart_09_total_revenues_and_growth.png", fig_num, "10-Year Total Consolidated GAAP Revenues & YoY Growth (FY21A–FY30E)")
    fig_num += 1
    add_chart(doc, "chart_10_ebitda_and_margins.png", fig_num, "GAAP Operating Gain, Core EBITDA & Margin Recovery (FY23A–FY30E)")
    fig_num += 1
    add_chart(doc, "chart_11_gaap_vs_adjusted_eps.png", fig_num, "GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY23A–FY30E)")
    fig_num += 1

    # Cash Flow & Balance Sheet Tables directly from Excel
    ws_bs = wb["Balance Sheet"]
    add_section_heading(doc, "Cash Flow Statement & Balance Sheet Summary ($M)", level=2)
    cf_rows_spec = [
        ("Consolidated Net Income", 6, "usd", False),
        ("Depreciation & Amortization", 7, "usd", False),
        ("Share-Based Compensation", 8, "usd", False),
        ("Cash from Operating Activities (CFO)", 13, "usd", True),
        ("Capital Expenditures", 16, "usd", False),
        ("Net Statutory Float Investment Purchases", 17, "usd", False),
        ("Free Cash Flow (CFO − CapEx)", 33, "usd", True),
        ("Distributable FCF (ex-Statutory Float Reinv.)", 35, "usd", True),
        ("Share Repurchases", 23, "usd", False),
        ("Cash Dividends Paid", 24, "usd", False),
    ]
    cf_tbl_rows, cf_bold = [], set()
    for idx, (lbl, r_no, fmt, is_b) in enumerate(cf_rows_spec):
        if is_b:
            cf_bold.add(idx)
        cf_tbl_rows.append([lbl] + [f"{ws_cf.cell(r_no, c).value:,.0f}" for c in c_idx])
    add_styled_table(doc, ["Cash Flow Summary ($M)"] + fin_hdr[1:], cf_tbl_rows, font_size=7.3, bold_rows=cf_bold)

    bs_rows_spec = [
        ("Cash & Cash Equivalents (Consolidated)", 6, "usd", False),
        ("Fixed Maturity & Equity Securities (Current)", 7, "usd", False),
        ("Long-Term Investments", 11, "usd", False),
        ("Goodwill & Other Intangibles", -1, "gw_int", False),
        ("Total Assets", 17, "usd", True),
        ("Medical Claims Payable (IBNR Reserve)", 20, "usd", False),
        ("Total Corporate Gross Debt", 41, "usd", True),
        ("Total Liabilities", 29, "usd", False),
        ("Total Shareholders' Equity", 34, "usd", True),
        ("Parent Company Unrestricted Cash (Memo)", 43, "usd", True),
        ("Regulated Insurance Float (Excluded from EV)", 44, "usd", False),
        ("Debt-to-Capital Ratio (Covenant <= 60%)", 46, "pct", True),
    ]
    bs_tbl_rows, bs_bold = [], set()
    for idx, (lbl, r_no, fmt, is_b) in enumerate(bs_rows_spec):
        if is_b:
            bs_bold.add(idx)
        vals = []
        for c in c_idx:
            if fmt == "gw_int":
                v = (ws_bs.cell(13, c).value or 0) + (ws_bs.cell(14, c).value or 0)
                vals.append(f"{v:,.0f}")
            elif fmt == "pct":
                vals.append(f"{ws_bs.cell(r_no, c).value*100:.1f}%")
            else:
                vals.append(f"{ws_bs.cell(r_no, c).value:,.0f}")
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, ["Balance Sheet & MCO Liquidity ($M)"] + fin_hdr[1:], bs_tbl_rows, font_size=7.3, bold_rows=bs_bold)

    add_chart(doc, "chart_12_cash_flow_and_fcf.png", fig_num, "Cash Flow Inflection: CFO, Levered FCF & Distributable FCF (FY23A–FY30E)")
    fig_num += 1
    add_chart(doc, "chart_13_capital_allocation_and_shares.png", fig_num, "Shareholder Returns (Buybacks & Dividends) and Diluted Share Count Reduction")
    fig_num += 1
    add_chart(doc, "chart_14_parent_cash_vs_regulated_float.png", fig_num, "Q3 2026 MCO Liquidity Architecture: Parent Unrestricted Cash ($2.4B) vs. Regulated Float ($48.1B)")
    fig_num += 1
    add_chart(doc, "chart_15_debt_leverage_and_maturities.png", fig_num, "Debt-to-Capital Deleveraging vs. 60% Covenant & Senior Note Maturity Schedule")
    fig_num += 1
    add_chart(doc, "chart_16_net_investment_income_float.png", fig_num, "Insurance Float Earnings Engine: $3B+ Annual Net Investment Income")
    fig_num += 1

    # =========================================================================
    # SECTION 9: VALUATION ANALYSIS & PRICE TARGET DERIVATION (Task 3 + Charts 27, 28, 32)
    # =========================================================================
    add_section_heading(doc, "9. Valuation Analysis & 12-Month Price Target ($513.00)", level=1)
    for sec_name in [
        "1. Critical MCO Valuation Rigor: Parent Unrestricted Cash vs. Regulated Insurance Float",
        "2. Weighted Average Cost of Capital (WACC) Build",
        "3. Discounted Cash Flow (DCF) Valuation — Base Case (`Case = 2`)",
    ]:
        add_section_heading(doc, clean_md_inline(sec_name), level=2)
        render_md_lines(doc, val_secs.get(sec_name, []))

    add_chart(doc, "chart_27_dcf_ev_to_equity_waterfall.png", fig_num, "Base Case DCF Perpetuity Enterprise Value to Equity Value Bridge ($157.2B → $128.7B / $592.25)")
    fig_num += 1
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", fig_num, "DCF 2-Way Sensitivity Heatmap: Implied Share Price ($) by WACC & Terminal Growth (g)")
    fig_num += 1

    for sec_name in [
        "4. Comparable Company Analysis (`Comparable Companies` Tab)",
        "5. Blended 12-Month Price Target & Scenario Reconciliation",
        "6. Key Catalysts & Valuation Risks",
    ]:
        add_section_heading(doc, clean_md_inline(sec_name), level=2)
        render_md_lines(doc, val_secs.get(sec_name, []))

    add_chart(doc, "chart_32_valuation_football_field.png", fig_num, "Valuation Football Field Summary — Multi-Methodology Implied Ranges vs. Current ($393.22) & Target ($513.00)")
    fig_num += 1

    # =========================================================================
    # SECTION 10: COMPREHENSIVE RISK ASSESSMENT (Task 1 Verbatim)
    # =========================================================================
    add_section_heading(doc, "10. Investment Risks & Mitigants", level=1)
    render_md_lines(doc, res_secs.get("9. Risk Assessment", []))

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_section_heading(doc, "Appendix A: Data Sources & Primary Filing References", level=1)
    render_md_lines(doc, res_secs.get("10. Data Sources & References", []))

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        "**Draft Status & Internal Review Only:** This Initiating Coverage document is a DRAFT prepared solely for internal equity research analyst review and quality assurance. It has NOT been approved for external publication, client distribution, or trade execution. Final sign-off is required by: [ANALYST NAME — REVIEW REQUIRED].",
        "**Not Investment Advice:** Nothing in this draft report, the accompanying Excel financial model (`ELV_Financial_Model_2026-11-30.xlsx`), or its valuation summaries constitutes personalized investment advice, a solicitation, or an offer to buy or sell securities of Elevance Health, Inc. (`NYSE: ELV`) or any comparable issuer.",
        "**Standardized Rating System:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings are anchored on a 12-month horizon and subject to change without notice based on quarterly earnings, regulatory developments, or market price movements.",
        "**Forward-Looking Statements & Assumptions:** Historical financial figures are extracted verbatim from SEC EDGAR filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, Form 8-K filings, and 2026 DEF 14A). All FY2026E–FY2030E projections, Benefit Expense Ratio paths, Carelon growth rates, WACC inputs, terminal growth rates, and peer multiples represent explicit analyst assumptions tagged [ASSUMPTION] and carry material forecasting uncertainty.",
        "**GAAP vs. Non-GAAP Reconciliation:** GAAP Operating Income, GAAP Net Income, and GAAP Diluted EPS are explicitly separated from Non-GAAP Adjusted Diluted EPS and Core EBITDA (inclusive of statutory float investment income). Stock-Based Compensation is strictly expensed in GAAP Operating Income and DCF Unlevered Free Cash Flow.",
    ]
    for d_txt in disclaimers:
        add_rich_paragraph(doc, d_txt, font_size=8.4, space_after=3.5, color=RGB_MUTED)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {fig_num - 1} embedded figures!")


if __name__ == "__main__":
    build_report()
