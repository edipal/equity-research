#!/usr/bin/env python3
"""
Programmatic Task 5 institutional DOCX assembly for UnitedHealth Group Incorporated (NYSE: UNH).
Reads verified metrics directly from model_snapshot.json (derived from LibreOffice-recalculated
UNH_Financial_Model_2026-11-30.xlsx), reuses Task 1 research prose verbatim with clean Word formatting
(ZERO raw markdown tokens), and embeds all 22 institutional 300 DPI PNG charts at <= 6.0" width.
"""

from __future__ import annotations
import json
import re
from pathlib import Path
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/UNH")
SNAP = json.loads((BASE / "data/model_snapshot.json").read_text())
RESEARCH_TEXT = (BASE / "reports/UNH_Research_Document_2026-11-30.md").read_text()
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/UNH_Initiation_Report_2026-11-30.docx"

M = SNAP["meta"]
V = SNAP["valuation"]
IS = SNAP["is"]
SEG = SNAP["segments"]
CF = SNAP["cf"]
BS = SNAP["bs"]
UFCF = SNAP["ufcf_5y"]
PEERS = SNAP["peers"]
SWG = SNAP["sensitivity_wacc_g"]
SWM = SNAP["sensitivity_wacc_mult"]

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F4F7FA"
ALERT_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x34)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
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


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into native Word runs with ZERO raw markdown tokens."""
    # Strip backticks first
    clean = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(clean)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            r = p.add_run(part[1:-1])
            r.italic = True
        else:
            r = p.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom border under section heading
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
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
    r.font.color.rgb = NAVY_RGB
    return p


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc: Document, text: str, bullet_char: str = "■", size: float = 9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char}  ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size - 0.5)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     right_align_from: int = 1):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    # Body rows
    for ri, row_vals in enumerate(rows):
        row = tbl.rows[ri + 1]
        prevent_row_split(row)
        is_hi = ri in highlight_rows
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(row_vals):
            cell = row.cells[ci]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_hi or (ci == 0 and "**" in str(val))
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc: Document, fname: str, caption: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(caption)
    r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.italic = True; r.font.color.rgb = GRAY_RGB


def extract_md_section(md_text: str, start_hdr: str, end_hdr: str | None) -> str:
    s = md_text.find(start_hdr)
    if s == -1:
        return ""
    s += len(start_hdr)
    if end_hdr:
        e = md_text.find(end_hdr, s)
        return md_text[s:e].strip() if e != -1 else md_text[s:].strip()
    return md_text[s:].strip()


def render_md_block(doc: Document, block: str):
    """Render markdown prose (subheadings, paragraphs, bullets, numbered lists — skipping raw tables) cleanly into Word."""
    lines = block.splitlines()
    buf = []
    in_table = False

    def flush():
        if buf:
            add_body_p(doc, " ".join(buf).strip())
            buf.clear()

    for line in lines:
        s = line.strip()
        if not s or s == "---":
            flush()
            in_table = False
            continue
        if s.startswith("|"):
            flush()
            in_table = True
            continue
        if in_table and s.startswith("*Source:"):
            in_table = False
            continue
        if s.startswith("### "):
            flush()
            add_sub_heading(doc, s[4:].strip())
        elif s.startswith("## "):
            flush()
            add_section_heading(doc, s[3:].strip())
        elif s.startswith("- "):
            flush()
            add_bullet_p(doc, s[2:].strip(), bullet_char="▪")
        elif re.match(r"^\d+\.\s+", s):
            flush()
            m = re.match(r"^(\d+\.)\s+(.*)$", s)
            add_bullet_p(doc, m.group(2).strip(), bullet_char=m.group(1))
        else:
            buf.append(s)
    flush()


def add_header_footer(doc: Document):
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    # Running Header (Pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = hdr.add_run(f"INITIATING COVERAGE: UnitedHealth Group Incorporated (NYSE: UNH)  |  BUY  |  Target: ${M['target_rounded']}.00  |  DRAFT ({M['report_date']})")
    r.font.name = "Calibri"; r.font.size = Pt(8); r.font.color.rgb = GRAY_RGB
    # Running Footer (Pages 2+)
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   UnitedHealth Group (NYSE: UNH)   |   Page ")
    rf.font.name = "Calibri"; rf.font.size = Pt(8); rf.font.color.rgb = GRAY_RGB
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    ftr._p.append(fld)


def build_docx():
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    # Usable text width = 8.5 - 1.3 = 7.2 inches; all charts <= 6.0" per task5 spec!

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB
    add_header_footer(doc)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR-SHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, ALERT_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"; br.font.size = Pt(8.2); br.font.bold = True; br.font.color.rgb = RED_RGB

    # Navy Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    c_left.width = Inches(4.9); c_right.width = Inches(2.3)
    shade_cell(c_left, NAVY_HEX); shade_cell(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_right, top=80, bottom=80, left=60, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("UnitedHealth Group Incorporated (NYSE: UNH)\n")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(16); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    rl3 = pl.add_run("Managed Care & Integrated Healthcare Services  |  Post-RADV Selloff Offers Compelling Entry into Turnaround")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(8.8); rl3.font.italic = True; rl3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    pr = c_right.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {M['rating']}\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0x92, 0xD0, 0x50)
    rr2 = pr.add_run(f"12M Target: ${M['target_rounded']}.00 (+{M['implied_return']*100:.1f}%)\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.bold = True; rr2.font.color.rgb = WHITE_RGB
    rr3 = pr.add_run(f"Price ({M['price_date']}): ${M['current_price']:.2f}\nReport Date: {M['report_date']}")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Key Statistics Bar
    add_styled_table(
        doc,
        ["Market Cap", "Economic EV*", "52W Range", "Fwd Div Yield", "12M Total Return", "WACC / g", "FY26E / FY27E GAAP EPS", "FY27E P/E"],
        [[
            f"${M['market_cap']/1e3:.1f}B", f"${M['current_ev']/1e3:.1f}B",
            f"${M['week52_low']:.2f}–${M['week52_high']:.2f}", f"{M['div_yield']*100:.2f}%",
            f"+{M['total_return']*100:.1f}%", f"{M['wacc']*100:.2f}% / {M['terminal_g']*100:.2f}%",
            f"${IS['gaap_eps']['FY2026E']:.2f} / ${IS['gaap_eps']['FY2027E']:.2f}",
            f"{M['current_price']/IS['gaap_eps']['FY2027E']:.1f}x"
        ]],
        col_widths=[0.85, 0.85, 1.15, 0.80, 0.90, 0.90, 1.15, 0.60],
        highlight_rows={0}, font_size=7.8, right_align_from=0,
    )

    # 4 Quantified Page 1 Investment Bullets
    add_bullet_p(doc, f"**Initiating at BUY with a ${M['target_rounded']}.00 12-Month Target (+{M['implied_return']*100:.1f}% Price Upside; +{M['total_return']*100:.1f}% Total Return):** November 2026's -19.8% policy selloff ($412.02 to $330.48, rebounding to ${M['current_price']:.2f}) over CMS's proposed RADV audit expansion and post-midterm rhetoric has reset UNH to 15.2x FY2027E GAAP EPS despite clear operational turnaround execution.")
    add_bullet_p(doc, "**Hemsley / DeVeydt Turnaround Delivering Tangible Inflection:** Through 9M 2026, consolidated MCR improved -180 bps YoY to 86.3% (88.4% Q3 vs. 89.9% Q3 2025), GAAP EBIT surged +26.7% YoY to $23,544M (7.0% margin), CFO jumped +35.0% YoY to $25,087M, and management raised FY2026 Adjusted EPS guidance for the third straight quarter to at least $20.50 (our Base: $20.67 Adjusted / $19.63 GAAP).")
    add_bullet_p(doc, "**Conservative Post-V28 Underwriting & Strict Managed Care Balance Sheet Rigor:** Our Base DCF (WACC 7.68%, g 2.50%, strict EOY discounting) keeps SBC strictly expensed in UFCF, deducts ONLY $1,200M of Parent Unrestricted Cash (excluding $85.4B of regulated insurance float), charges $1.8B–$3.1B/yr of statutory RBC capital retention, and caps FY2030E EBIT margin at 8.16% (-55 bps below FY2023 peak).")
    add_bullet_p(doc, f"**Compelling 3.3:1 Risk/Reward Asymmetry & Optum Value Support:** Our 40/20/20/20 triangulation blends DCF Perpetuity (${V['dcf_perp_base']:.2f}), DCF Exit Multiple (${V['dcf_exit_base']:.2f}), Managed Care Comps (${V['comps_blend_base']:.2f}), and UHC vs. Optum SOTP (${V['sotp_base']:.2f}) to ${M['target_raw']:.2f} (rounded ${M['target_rounded']}.00). Probability-weighted expected value is ${V['prob_weighted']:.2f} (Bear ${V['bear_target']:.2f} / Base ${V['base_target']:.2f} / Bull ${V['bull_target']:.2f}).")

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_vs_benchmarks.png",
              f"Figure 1: UNH 5-Year Share Price Performance vs. S&P 500 & XLV Health Care ETF with ${M['target_rounded']}.00 12M Target (Close: {M['price_date']}).",
              width_in=5.85)

    doc.add_page_break()

    # Compact Financial Summary Table cleanly intact at top of Page 2
    add_sub_heading(doc, "Headline Financial Summary (FY2022A–FY2030E, USD Millions except Per-Share)")
    add_styled_table(
        doc,
        ["Financial Summary ($M, except EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        [
            ["Consolidated Revenue", f"{IS['revenue']['FY2022A']:,.0f}", f"{IS['revenue']['FY2023A']:,.0f}", f"{IS['revenue']['FY2024A']:,.0f}", f"{IS['revenue']['FY2025A']:,.0f}", f"{IS['revenue']['LTM Q3 26']:,.0f}", f"{IS['revenue']['FY2026E']:,.0f}", f"{IS['revenue']['FY2027E']:,.0f}", f"{IS['revenue']['FY2028E']:,.0f}", f"{IS['revenue']['FY2029E']:,.0f}", f"{IS['revenue']['FY2030E']:,.0f}"],
            ["Medical Care Ratio (MCR %)", f"{IS['mcr']['FY2022A']*100:.1f}%", f"{IS['mcr']['FY2023A']*100:.1f}%", f"{IS['mcr']['FY2024A']*100:.1f}%", f"{IS['mcr']['FY2025A']*100:.1f}%", f"{IS['mcr']['LTM Q3 26']*100:.1f}%", f"{IS['mcr']['FY2026E']*100:.1f}%", f"{IS['mcr']['FY2027E']*100:.1f}%", f"{IS['mcr']['FY2028E']*100:.1f}%", f"{IS['mcr']['FY2029E']*100:.1f}%", f"{IS['mcr']['FY2030E']*100:.1f}%"],
            ["GAAP Operating Income (EBIT)", f"{IS['ebit']['FY2022A']:,.0f}", f"{IS['ebit']['FY2023A']:,.0f}", f"{IS['ebit']['FY2024A']:,.0f}", f"{IS['ebit']['FY2025A']:,.0f}", f"{IS['ebit']['LTM Q3 26']:,.0f}", f"{IS['ebit']['FY2026E']:,.0f}", f"{IS['ebit']['FY2027E']:,.0f}", f"{IS['ebit']['FY2028E']:,.0f}", f"{IS['ebit']['FY2029E']:,.0f}", f"{IS['ebit']['FY2030E']:,.0f}"],
            ["GAAP Operating Margin (%)", f"{IS['ebit_margin']['FY2022A']*100:.1f}%", f"{IS['ebit_margin']['FY2023A']*100:.1f}%", f"{IS['ebit_margin']['FY2024A']*100:.1f}%", f"{IS['ebit_margin']['FY2025A']*100:.1f}%", f"{IS['ebit_margin']['LTM Q3 26']*100:.1f}%", f"{IS['ebit_margin']['FY2026E']*100:.1f}%", f"{IS['ebit_margin']['FY2027E']*100:.1f}%", f"{IS['ebit_margin']['FY2028E']*100:.1f}%", f"{IS['ebit_margin']['FY2029E']*100:.1f}%", f"{IS['ebit_margin']['FY2030E']*100:.1f}%"],
            ["GAAP Diluted EPS ($/sh)", f"${IS['gaap_eps']['FY2022A']:.2f}", f"${IS['gaap_eps']['FY2023A']:.2f}", f"${IS['gaap_eps']['FY2024A']:.2f}", f"${IS['gaap_eps']['FY2025A']:.2f}", f"${IS['gaap_eps']['LTM Q3 26']:.2f}", f"${IS['gaap_eps']['FY2026E']:.2f}", f"${IS['gaap_eps']['FY2027E']:.2f}", f"${IS['gaap_eps']['FY2028E']:.2f}", f"${IS['gaap_eps']['FY2029E']:.2f}", f"${IS['gaap_eps']['FY2030E']:.2f}"],
            ["Non-GAAP Adjusted EPS ($/sh)", f"${IS['adj_eps']['FY2022A']:.2f}", f"${IS['adj_eps']['FY2023A']:.2f}", f"${IS['adj_eps']['FY2024A']:.2f}", f"${IS['adj_eps']['FY2025A']:.2f}", f"${IS['adj_eps']['LTM Q3 26']:.2f}", f"${IS['adj_eps']['FY2026E']:.2f}", f"${IS['adj_eps']['FY2027E']:.2f}", f"${IS['adj_eps']['FY2028E']:.2f}", f"${IS['adj_eps']['FY2029E']:.2f}", f"${IS['adj_eps']['FY2030E']:.2f}"],
            ["Cash Flow from Operations", f"{CF['cfo']['FY2022A']:,.0f}", f"{CF['cfo']['FY2023A']:,.0f}", f"{CF['cfo']['FY2024A']:,.0f}", f"{CF['cfo']['FY2025A']:,.0f}", f"{CF['cfo']['LTM Q3 26']:,.0f}", f"{CF['cfo']['FY2026E']:,.0f}", f"{CF['cfo']['FY2027E']:,.0f}", f"{CF['cfo']['FY2028E']:,.0f}", f"{CF['cfo']['FY2029E']:,.0f}", f"{CF['cfo']['FY2030E']:,.0f}"],
            ["Levered Free Cash Flow", f"{CF['fcf']['FY2022A']:,.0f}", f"{CF['fcf']['FY2023A']:,.0f}", f"{CF['fcf']['FY2024A']:,.0f}", f"{CF['fcf']['FY2025A']:,.0f}", f"{CF['fcf']['LTM Q3 26']:,.0f}", f"{CF['fcf']['FY2026E']:,.0f}", f"{CF['fcf']['FY2027E']:,.0f}", f"{CF['fcf']['FY2028E']:,.0f}", f"{CF['fcf']['FY2029E']:,.0f}", f"{CF['fcf']['FY2030E']:,.0f}"],
        ],
        col_widths=[1.75] + [0.545]*10,
        highlight_rows={2, 4}, font_size=7.0, right_align_from=1,
    )
    p_fn = doc.add_paragraph("*Economic EV ($397.4B) deducts ONLY $1,200M Parent Unrestricted Cash (Q3 2026 10-Q p. 24), excluding $85.4B regulated insurance float. Sources: UNH FY24/FY25 10-K, Q3 2026 10-Q, Base Case Model [ASSUMPTION].")
    p_fn.runs[0].font.size = Pt(7.2); p_fn.runs[0].font.italic = True; p_fn.runs[0].font.color.rgb = GRAY_RGB

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & TURNAROUND ARCHITECTURE
    # =========================================================================
    add_section_heading(doc, "1. INVESTMENT THESIS & THE 2025–2026 STRATEGIC RESET")
    add_body_p(doc, "We initiate coverage of UnitedHealth Group Incorporated (NYSE: UNH) with a **BUY** rating and a **12-month Price Target of $451.00**, implying **+28.3% price upside** and **+31.0% total return** (including its 2.64% forward dividend yield at $9.28/share annualized) from the November 27, 2026 closing price of $351.41. Having de-rated -44.3% from its November 2024 all-time high of $630.73 during an extraordinary convergence of cyberattack disruption, CMS V28 Medicare Advantage funding cuts, medical utilization inflation, and Optum Health value-based care mispricing, UNH now sits at a decisive operational inflection point that has been obscured by mid-November 2026 regulatory headlines.")
    add_body_p(doc, "Our thesis rests on five falsifiable pillars: (1) **Proven MCR Stabilization and Pricing Discipline**, evidenced by -180 bps YoY improvement in 9M 2026 MCR to 86.3% after deliberately shedding ~935,000 unprofitable Medicare Advantage lives and repricing ~60% of fully insured commercial risk; (2) **Optum Health Value-Based Care Inflection**, swinging from $(278)M GAAP EBIT in FY2025 to $3,066M (4.3% margin) in 9M 2026 after renegotiating 90% of payer risk contracts and integrating Amedisys; (3) **High-Margin Optum Insight AI & Optum Financial Compounding**, operating at 22.6% margins in 9M 2026 with $1.5B in AI commercialization underway; (4) **Balance Sheet Deleveraging & Capital Return Inflection**, reducing Debt-to-Capital from 43.9% at YE 2025 toward the 40.0% target while initiating a new 50M-share repurchase authorization; and (5) **Severe Valuation Dislocation**, pricing UNH at 15.2x FY2027E GAAP EPS despite Optum representing ~61% of sum-of-the-parts enterprise value.")
    add_chart(doc, "chart_07_mcr_and_ocr_trajectory.png", "Figure 2: Consolidated Medical Care Ratio (MCR) & Operating Cost Ratio (OCR) Reset and Recovery Trajectory (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_10_gaap_vs_adjusted_eps.png", "Figure 3: GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS Recovery Trajectory (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_15_statutory_float_vs_parent_cash.png", "Figure 4: Managed Care Balance Sheet Rigor — $86.6B Consolidated Cash & Investments vs. $1.2B Parent Unrestricted Cash (Q3 2026).", width_in=5.7)

    # =========================================================================
    # SECTION 2: COMPANY 101 — OVERVIEW, HISTORY, MANAGEMENT & GOVERNANCE
    # =========================================================================
    add_section_heading(doc, "2. COMPANY OVERVIEW & DUAL-PLATFORM BUSINESS MODEL")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 1. COMPANY OVERVIEW", "## 2. COMPANY HISTORY"))
    add_chart(doc, "chart_02_consolidated_revenue_growth.png", "Figure 5: Consolidated GAAP Revenue ($B) & YoY Growth Rate (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 6: Consolidated Revenue by Operating Platform (UnitedHealthcare vs. External Optum) & Intercompany Eliminations (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 7: Geographic Revenue Mix — U.S. Domestic vs. International / South America Exit (FY22A–FY30E).", width_in=5.7)

    add_section_heading(doc, "3. COMPANY HISTORY & STRATEGIC EVOLUTION")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 2. COMPANY HISTORY & STRATEGIC EVOLUTION", "## 3. MANAGEMENT TEAM"))

    add_section_heading(doc, "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "## 4. PRODUCTS & SERVICES"))

    # =========================================================================
    # SECTION 3: PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITIVE LANDSCAPE
    # =========================================================================
    add_section_heading(doc, "5. PRODUCTS, SERVICES & SEGMENT ARCHITECTURE")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 4. PRODUCTS & SERVICES", "## 5. CUSTOMERS & GO-TO-MARKET"))
    add_chart(doc, "chart_05_uhc_subsegment_revenue_mix.png", "Figure 8: UnitedHealthcare Revenue Composition by Business Line (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_06_optum_subsegment_revenue_mix.png", "Figure 9: Optum Gross Segment Revenue Composition Incorporating 2026 Optum Financial Realignment (FY22A–FY30E).", width_in=5.8)

    add_section_heading(doc, "6. CUSTOMERS, GO-TO-MARKET & OPERATIONAL KPIs")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 5. CUSTOMERS & GO-TO-MARKET STRATEGY", "## 6. INDUSTRY OVERVIEW"))
    add_chart(doc, "chart_11_uhc_membership_profile.png", "Figure 10: UnitedHealthcare Medical Membership by Product Segment (FY22A–FY30E, Millions).", width_in=5.8)
    add_chart(doc, "chart_12_optum_rx_scripts_and_pmpm.png", "Figure 11: Optum Rx Annual Adjusted Scripts (M) & Implied UHC Revenue PMPM (FY22A–FY30E).", width_in=5.8)

    add_section_heading(doc, "7. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 6. INDUSTRY OVERVIEW & REGULATORY LANDSCAPE", "## 7. COMPETITIVE LANDSCAPE"))
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 7. COMPETITIVE LANDSCAPE", "## 8. MARKET OPPORTUNITY"))
    add_chart(doc, "chart_16_peer_fwd_pe_comparison.png", "Figure 12: Managed Care & Healthcare Services Peer Group Forward P/E Benchmarking (as of 2026-11-30).", width_in=5.8)
    add_chart(doc, "chart_17_peer_ev_ebitda_vs_margin.png", "Figure 13: Peer Economic LTM EV/EBITDA vs. EBITDA Margin (Parent-Cash EV Basis).", width_in=5.7)
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "## 9. COMPREHENSIVE RISK ASSESSMENT"))

    # =========================================================================
    # SECTION 4: FINANCIAL MODEL, PROJECTION ASSUMPTIONS & CAPITAL ALLOCATION
    # =========================================================================
    add_section_heading(doc, "8. INTEGRATED 3-STATEMENT FINANCIAL MODEL & PROJECTION ASSUMPTIONS")
    add_body_p(doc, "Our 9-tab integrated workbook (UNH_Financial_Model_2026-11-30.xlsx, 1,576 live formulas, zero errors, Balance Sheet Check = 0.00 across Bear, Base, and Bull scenarios) models all four reporting segments plus intercompany eliminations explicitly through FY2030E. Key Base Case forward assumptions [ASSUMPTION] include:")
    add_bullet_p(doc, "**Consolidated Revenue CAGR of 4.7% (FY2025A–FY2030E, $447.6B to $564.1B):** FY2026E grows just +0.7% ($450.8B) as UNH absorbs ~935K Medicare Advantage membership exits, ACA exchange shrinkage, and Optum Health VBC contract pruning. Growth re-accelerates to +3.8% in FY2027E ($467.9B) and +6.1%–6.6% in FY2028E–FY2030E led by Optum Insight (+9.0%–10.5%/yr), Optum Health (+7.5%–8.5% post-2027), and aging-driven Medicare Advantage normalization.")
    add_bullet_p(doc, "**Conservative Margin Normalization (FY2030E EBIT Margin 8.16%, Below FY2023 Peak 8.71%):** Base MCR improves -165 bps in FY2026E to 87.5% (anchored to 9M 2026 actual 86.3% plus seasonal Q4), then gradually declines to 85.8% by FY2030E — remaining +260 bps conservatively above FY2023's pre-V28 83.2%. Rising Optum Services mix nudges consolidated OCR gently from 13.1% (FY2026E) to 13.4% (FY2030E), partially offset by $1.5B AI automation.")
    add_bullet_p(doc, "**Cash Flow Quality & Capital Allocation:** Operating cash flow recovers from $19.7B (FY2025A) to $27.1B (FY2026E) and $43.3B (FY2030E), supporting $4.0B net debt paydown in FY2026E (reaching ~41.1% Debt/Cap in FY26E and <39% in FY27E), 5.0%–6.5% annual DPS growth, and $6.0B–$11.0B/yr in common share repurchases under the expanded 50M-share Board authorization.")

    # Full Segment Revenue & EBIT Table
    add_sub_heading(doc, "Table 1: Segment Revenue, Intercompany Eliminations & Operating Earnings ($ Millions)")
    seg_cols = ["Segment Line Item ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    p10 = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    seg_rows = [
        ["UnitedHealthcare Revenue"] + [f"{SEG['uhc_total'][p]:,.0f}" for p in p10],
        ["Optum Health Revenue"] + [f"{SEG['optum_health'][p]:,.0f}" for p in p10],
        ["Optum Insight Revenue (incl. Fin.)"] + [f"{SEG['optum_insight'][p]:,.0f}" for p in p10],
        ["Optum Rx Revenue"] + [f"{SEG['optum_rx'][p]:,.0f}" for p in p10],
        ["Optum Total Revenue (net interseg.)"] + [f"{SEG['optum_total'][p]:,.0f}" for p in p10],
        ["Intercompany Eliminations"] + [f"({abs(SEG['cons_elim'][p]):,.0f})" for p in p10],
        ["**Consolidated GAAP Revenue**"] + [f"{SEG['cons_rev'][p]:,.0f}" for p in p10],
        ["UnitedHealthcare EBIT"] + [f"{SEG['ebit_uhc'][p]:,.0f}" for p in p10],
        ["Optum Health EBIT"] + [f"{SEG['ebit_opt_health'][p]:,.0f}" for p in p10],
        ["Optum Insight EBIT"] + [f"{SEG['ebit_opt_insight'][p]:,.0f}" for p in p10],
        ["Optum Rx EBIT"] + [f"{SEG['ebit_opt_rx'][p]:,.0f}" for p in p10],
        ["**Consolidated GAAP EBIT**"] + [f"{IS['ebit'][p]:,.0f}" for p in p10],
    ]
    add_styled_table(doc, seg_cols, seg_rows, col_widths=[1.80] + [0.54]*10, highlight_rows={6, 11}, font_size=6.8)
    add_chart(doc, "chart_08_segment_ebit_evolution.png", "Figure 14: Segment GAAP Operating Earnings (EBIT) Recovery Mix (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_09_segment_operating_margins.png", "Figure 15: Segment Operating Margin Comparison Across Reporting Units (FY22A–FY30E).", width_in=5.8)

    # Full Cash Flow & Balance Sheet Summary Table
    add_sub_heading(doc, "Table 2: Cash Flow Statement & Balance Sheet Summary ($ Millions)")
    bs_p10 = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    cfbs_rows = [
        ["Cash Flow from Operations (CFO)"] + [f"{CF['cfo'][p]:,.0f}" for p in p10],
        ["Capital Expenditures"] + [f"({abs(CF['capex'][p]):,.0f})" for p in p10],
        ["**Levered Free Cash Flow (FCF)**"] + [f"{CF['fcf'][p]:,.0f}" for p in p10],
        ["Common Share Repurchases"] + [f"({abs(CF['buybacks'][p]):,.0f})" for p in p10],
        ["Cash Dividends Paid"] + [f"({abs(CF['dividends'][p]):,.0f})" for p in p10],
        ["Consolidated Cash & Investments"] + [f"{BS['cash_and_inv'][p]:,.0f}" for p in bs_p10],
        ["**Parent Unrestricted Cash ONLY**"] + [f"{BS['parent_cash'][p]:,.0f}" for p in bs_p10],
        ["Total Assets"] + [f"{BS['total_assets'][p]:,.0f}" for p in bs_p10],
        ["Medical Costs Payable (IBNR)"] + [f"{BS['mcp'][p]:,.0f}" for p in bs_p10],
        ["Total Gross Financial Debt"] + [f"{BS['gross_debt'][p]:,.0f}" for p in bs_p10],
        ["Total Equity (incl. NCI)"] + [f"{BS['total_equity'][p]:,.0f}" for p in bs_p10],
        ["Debt-to-Total-Capital Ratio (%)"] + [f"{BS['debt_to_cap'][p]*100:.1f}%" for p in bs_p10],
    ]
    add_styled_table(doc, ["Cash Flow / Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM/Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                     cfbs_rows, col_widths=[1.80] + [0.54]*10, highlight_rows={2, 6, 11}, font_size=6.8)
    add_chart(doc, "chart_13_cfo_capex_and_fcf.png", "Figure 16: Operating Cash Flow, Levered Free Cash Flow & FCF Margin (FY22A–FY30E).", width_in=5.8)
    add_chart(doc, "chart_14_capital_allocation_returns.png", "Figure 17: Capital Return Deployment (Dividends & Buybacks) & Deleveraging Trajectory (FY22A–FY30E).", width_in=5.8)

    # =========================================================================
    # SECTION 5: MULTI-METHODOLOGY VALUATION ANALYSIS & SCENARIOS
    # =========================================================================
    add_section_heading(doc, "9. MULTI-METHODOLOGY VALUATION ANALYSIS & SCENARIO TRIANGULATION")
    add_body_p(doc, f"We triangulate UnitedHealth's intrinsic and relative value across four complementary methodologies weighted **40% DCF Perpetuity Growth / 20% DCF Exit Multiple / 20% Managed Care & Healthcare Services Comps / 20% UHC vs. Optum Sum-of-the-Parts (SOTP)**, yielding an unrounded 12-month target of **${M['target_raw']:.2f}** and a **Headline 12-Month Target Price of ${M['target_rounded']}.00** (**+{M['implied_return']*100:.1f}% price upside**, **+{M['total_return']*100:.1f}% total return**, **BUY**). Critically, every enterprise-to-equity bridge strictly deducts **ONLY $1,200M of Parent Unrestricted Cash** (Q3 2026 10-Q p. 24), alongside $74,331M Gross Debt and $7,449M NCI ($80,580M Net Non-Equity Claims), and keeps Stock-Based Compensation strictly expensed in GAAP EBIT and UFCF.")

    # WACC & UFCF Tables
    add_sub_heading(doc, "Table 3: Gross-Capitalization WACC Build (7.68%) & Enterprise Value Bridge")
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, 2026-11-30)", f"{M['rf']*100:.2f}%", "Diluted Market Cap (901.505M TSM sh × $351.41)", f"${M['market_cap']:,.1f}M"],
        ["Blume-Adjusted Beta ((2/3)*0.558 + (1/3)*1.00)", f"{M['beta_blume']:.2f}x", "Plus: Total Gross Financial Debt (Q3 26 10-Q)", f"${M['gross_debt']:,.1f}M"],
        ["Equity Risk Premium (ERP) [ASSUMPTION]", f"{M['erp']*100:.2f}%", "Plus: Preferred Stock ($0) & NCI ($6,033M+$1,416M)", f"${M['nci']:,.1f}M"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{M['ke']*100:.2f}%", "Less: Parent Unrestricted Cash ONLY (Q3 26 p.24)", f"(${M['parent_cash']:,.1f}M)"],
        ["Pre-Tax Kd (A2/A+ Rating) / After-Tax Kd (24% Tax)", f"{M['kd_pretax']*100:.2f}% / {M['kd_aftertax']*100:.2f}%", "**Current Economic Enterprise Value (EV)**", f"${M['current_ev']:,.1f}M"],
        ["Gross-Cap Weights (Equity / Debt / Preferred)", f"{M['we']*100:.1f}% / {M['wd']*100:.1f}% / 0.0%", "**Weighted Average Cost of Capital (WACC)**", f"{M['wacc']*100:.2f}%"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Enterprise Value Bridge Component", "Value"],
                     wacc_rows, col_widths=[2.45, 1.05, 2.55, 1.15], highlight_rows={5}, font_size=7.6, right_align_from=1)
    add_chart(doc, "chart_18_wacc_and_capital_structure.png", "Figure 18: Gross-Capitalization WACC Build (7.68%) & Capital Structure Weights.", width_in=5.8)

    add_sub_heading(doc, "Table 4: Explicit 5-Year Unlevered Free Cash Flow & EOY Present Value ($ Millions)")
    yrs5 = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    ufcf_rows = [
        ["GAAP EBIT (SBC Strictly Expensed)"] + [f"{UFCF[y]['ebit']:,.0f}" for y in yrs5] + [f"{sum(UFCF[y]['ebit'] for y in yrs5):,.0f}"],
        ["NOPAT (EBIT × (1 - Effective Tax Rate))"] + [f"{UFCF[y]['nopat']:,.0f}" for y in yrs5] + [f"{sum(UFCF[y]['nopat'] for y in yrs5):,.0f}"],
        ["Plus: Depreciation & Amortization"] + [f"{UFCF[y]['da']:,.0f}" for y in yrs5] + [f"{sum(UFCF[y]['da'] for y in yrs5):,.0f}"],
        ["Less: Capital Expenditures"] + [f"({abs(UFCF[y]['capex']):,.0f})" for y in yrs5] + [f"({sum(abs(UFCF[y]['capex']) for y in yrs5):,.0f})"],
        ["Less: Statutory RBC Capital & NWC Retention"] + [f"({abs(UFCF[y]['stat_nwc']):,.0f})" for y in yrs5] + [f"({sum(abs(UFCF[y]['stat_nwc']) for y in yrs5):,.0f})"],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [f"{UFCF[y]['ufcf']:,.0f}" for y in yrs5] + [f"{sum(UFCF[y]['ufcf'] for y in yrs5):,.0f}"],
        ["**PV of Explicit UFCF (EOY @ 7.68% WACC)**"] + [f"{UFCF[y]['pv_ufcf']:,.0f}" for y in yrs5] + [f"{V['dcf_perp_pv_ufcf']:,.0f}"],
    ]
    add_styled_table(doc, ["UFCF Line Item ($M)"] + yrs5 + ["5Y Sum"], ufcf_rows, col_widths=[2.40] + [0.80]*6, highlight_rows={5, 6}, font_size=7.6)
    add_body_p(doc, f"**Terminal Value & Diagnostic Transparency:** Applying EOY Year 5 discounting (t = 5.0) at 7.68% WACC, our Perpetuity Growth method (g = 2.50%) generates PV of Terminal Value of ${V['dcf_perp_pv_tv']:,.1f}M (**{V['dcf_perp_tv_pct']*100:.1f}% of EV**), total EV of ${V['dcf_perp_ev']:,.1f}M (implying {V['dcf_perp_imp_mult']:.2f}x FY2030E EBITDA), and an intrinsic value of **${V['dcf_perp_base']:.2f}/share**. In strict compliance with institutional discipline, we DO NOT manipulate WACC or g to force TV% into the 50%–70% mature-company diagnostic band; rather, we disclose that UNH's low-beta 7.68% WACC and multi-year margin recovery naturally weight cash flows toward Years 5+, and we anchor our blended target with our **Exit Multiple DCF** (10.5x FY30E EBITDA, EOY: **${V['dcf_exit_base']:.2f}/sh**, implying just {V['dcf_exit_imp_g']*100:.2f}% perpetual g), **Comps** (**${V['comps_blend_base']:.2f}/sh**), and **SOTP** (**${V['sotp_base']:.2f}/sh**).")
    add_chart(doc, "chart_19_ufcf_bridge_and_pv.png", "Figure 19: 5-Year Unlevered Free Cash Flow & EOY Present Value Profile (FY26E–FY30E).", width_in=5.8)

    # Sensitivity Tables + Heatmap
    add_sub_heading(doc, "Table 5: Live-Formula 5×5 DCF Sensitivity — WACC vs. Terminal Growth Rate (g)")
    s_hdr = ["WACC \\ Terminal g"] + [f"{g*100:.2f}%" for g in SWG["g_axis"]]
    s_rows = []
    for ri, w in enumerate(SWG["wacc_axis"]):
        lbl = f"**{w*100:.2f}% (Base)**" if ri == 2 else f"{w*100:.2f}%"
        s_rows.append([lbl] + [f"${val:,.2f}" for val in SWG["grid"][ri]])
    add_styled_table(doc, s_hdr, s_rows, col_widths=[1.70] + [1.10]*5, highlight_rows={2}, font_size=7.8)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20: DCF Perpetuity Growth 2-Way Sensitivity Heatmap — WACC vs. Terminal Growth Rate (Center = $529.46).", width_in=5.7)

    # Comps & SOTP Tables
    add_sub_heading(doc, "Table 6: Managed Care & Healthcare Services Peer Comps (Parent-Cash Economic EV Basis)")
    p_rows = []
    for p in PEERS:
        p_rows.append([
            f"**{p['name']} ({p['ticker']})**" if p["ticker"] == "UNH" else f"{p['name']} ({p['ticker']})",
            f"${p['price']:.2f}", f"${p['mcap']:,.0f}", f"${p['ev']:,.0f}",
            f"{p['ebitda_margin']*100:.1f}%", f"{p['fwd_pe']:.1f}x" if p["fwd_pe"] else "NM",
            f"{p['ev_ebitda']:.1f}x" if p["ev_ebitda"] else "NM", f"{p['ev_rev']:.2f}x" if p["ev_rev"] else "NM"
        ])
    add_styled_table(doc, ["Company (Ticker)", "Price", "Mkt Cap", "Econ. EV", "EBITDA %", "Fwd P/E", "EV/EBITDA", "EV/Rev"],
                     p_rows, col_widths=[2.15, 0.65, 0.80, 0.80, 0.70, 0.70, 0.75, 0.65], highlight_rows={len(p_rows)-1}, font_size=7.4)

    add_sub_heading(doc, "Table 7: UHC vs. Optum Sum-of-the-Parts (SOTP) Valuation — FY2027E Segment EBITDA")
    sotp_t_rows = [
        [s["name"], f"${s['ebit']:,.1f}", f"${s['da']:,.1f}", f"${s['ebitda']:,.1f}", f"{s['mult_low']:.1f}x", f"{s['mult_base']:.1f}x", f"{s['mult_high']:.1f}x", f"${s['ev_base']:,.1f}"]
        for s in V["sotp_segments"]
    ]
    sotp_t_rows.append(["**Total SOTP Enterprise Value**", f"${IS['ebit']['FY2027E']:,.1f}", f"${IS['da']['FY2027E']:,.1f}", f"${IS['ebitda']['FY2027E']:,.1f}", "10.5x", f"{V['sotp_mult_base']:.2f}x", "13.1x", f"${V['sotp_ev_base']:,.1f}"])
    sotp_t_rows.append(["**Implied SOTP Share Price (after -$80.6B Net Claims)**", "", "", "", f"${V['sotp_low']:.2f}", f"${V['sotp_base']:.2f}", f"${V['sotp_high']:.2f}", f"${V['sotp_ev_base']-80580:,.1f}"])
    add_styled_table(doc, ["Operating Segment", "FY27E EBIT", "FY27E D&A", "FY27E EBITDA", "Low", "Base", "High", "Base EV ($M)"],
                     sotp_t_rows, col_widths=[2.15, 0.75, 0.68, 0.82, 0.58, 0.65, 0.58, 0.99], highlight_rows={4, 5}, font_size=7.3)
    add_chart(doc, "chart_20_sotp_ev_breakdown.png", "Figure 21: UnitedHealthcare vs. Optum Sum-of-the-Parts (SOTP) Valuation Waterfall (FY2027E Segment EBITDA).", width_in=5.8)

    # Final Triangulation & Scenario Tables + Football Field
    add_sub_heading(doc, "Table 8: Blended 12-Month Target Price Reconciliation & Scenario Probability Cross-Check")
    tri_rows = [
        ["DCF — Perpetuity Growth (7.68% WACC, 2.50% g, EOY)", f"${V['dcf_perp_low']:.2f}", f"${V['dcf_perp_base']:.2f}", f"${V['dcf_perp_high']:.2f}", "40%", f"${0.40*V['dcf_perp_base']:.2f}", f"+{(V['dcf_perp_base']/M['current_price']-1)*100:.1f}%"],
        ["DCF — Exit Multiple (10.5x FY30E EBITDA, EOY)", f"${V['dcf_exit_low']:.2f}", f"${V['dcf_exit_base']:.2f}", f"${V['dcf_exit_high']:.2f}", "20%", f"${0.20*V['dcf_exit_base']:.2f}", f"+{(V['dcf_exit_base']/M['current_price']-1)*100:.1f}%"],
        ["Managed Care & Healthcare Services Comps (FY27E)", f"${V['comps_blend_low']:.2f}", f"${V['comps_blend_base']:.2f}", f"${V['comps_blend_high']:.2f}", "20%", f"${0.20*V['comps_blend_base']:.2f}", f"+{(V['comps_blend_base']/M['current_price']-1)*100:.1f}%"],
        ["UHC vs. Optum Sum-of-the-Parts (FY27E EBITDA)", f"${V['sotp_low']:.2f}", f"${V['sotp_base']:.2f}", f"${V['sotp_high']:.2f}", "20%", f"${0.20*V['sotp_base']:.2f}", f"+{(V['sotp_base']/M['current_price']-1)*100:.1f}%"],
        ["**Blended 12M Target Price (Unrounded / Rounded)**", f"${V['blended_low']:.2f}", f"${V['blended_base']:.2f} (${M['target_rounded']})", f"${V['blended_high']:.2f}", "100%", f"${M['target_rounded']}.00", f"+{M['implied_return']*100:.1f}% (BUY)"],
        ["**Scenario Probability-Weighted (25/55/20 Bear/Base/Bull)**", f"${V['bear_target']:.2f}", f"${V['prob_weighted']:.2f}", f"${V['bull_target']:.2f}", "100%", f"${V['prob_weighted']:.2f}", f"+{(V['prob_weighted']/M['current_price']-1)*100:.1f}%"],
    ]
    add_styled_table(doc, ["Valuation Methodology", "Low", "Base", "High", "Wt.", "Contrib.", "Implied Return"],
                     tri_rows, col_widths=[2.45, 0.72, 1.00, 0.72, 0.50, 0.76, 1.05], highlight_rows={4, 5}, font_size=7.4)
    add_chart(doc, "chart_32_valuation_football_field.png", f"Figure 22: Institutional Valuation Football Field — Current Close ${M['current_price']:.2f} vs. 12M Target ${M['target_rounded']}.00 (BUY).", width_in=5.9)

    # =========================================================================
    # SECTION 6: COMPREHENSIVE RISK ASSESSMENT & CATALYSTS
    # =========================================================================
    add_section_heading(doc, "10. COMPREHENSIVE RISK ASSESSMENT & DATED CATALYST CALENDAR")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 9. COMPREHENSIVE RISK ASSESSMENT", "## 10. DATA SOURCES"))

    add_sub_heading(doc, "Table 9: Upcoming Coverage Catalyst Calendar (Q4 2026 – Q4 2027)")
    cat_rows = [
        ["Q4 2026 (Imminent)", "South America (Banmédica) Divestiture Close", "Modest Positive", "Removes remaining held-for-sale LatAm drag and FX noise."],
        ["2027-01-19", "CMS RADV Proposed Rule Public Comment Deadline", "High Volatility", "Clarification of audit scope/extrapolation removes Nov 2026 overhang."],
        ["Late Jan 2027", "Q4 2026 Earnings & Formal FY2027 Guidance", "High Positive", "Delivery of >=$20.50 FY26 Adj EPS, 40% Debt/Cap, and FY27E guide."],
        ["Feb – Apr 2027", "CMS 2028 MA Advance & Final Rate Notices", "High Positive", "First clean post-V28 rate update cycle; supports 2028 margin expansion."],
        ["H1 2027", "Federal Court Ruling on Special Master FCA Report", "High Binary", "Favorable ruling on 2011 FCA case & DOJ update could trigger re-rating."],
        ["Oct 2027", "CMS Payment Year 2028 Star Ratings Release", "Medium-High", "Rebound back above 75%+ in 4+ Stars following 11/12 HEDIS improvements."],
    ]
    add_styled_table(doc, ["Target Date", "Catalyst / Milestone", "Expected Impact", "Key Analytical Watch Items"],
                     cat_rows, col_widths=[1.15, 2.15, 1.00, 2.90], font_size=7.8, right_align_from=4)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_section_heading(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILING REFERENCES")
    render_md_block(doc, extract_md_section(RESEARCH_TEXT, "## 10. DATA SOURCES & REFERENCES", None))

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body_p(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This initiating coverage report and all accompanying financial models, valuation summaries, and charts have been prepared strictly as an internal research draft for institutional analyst review by **[ANALYST NAME — REVIEW REQUIRED]**. This document has NOT been published externally, does NOT constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, and must undergo full human analyst verification and supervisory compliance approval prior to any external distribution.", size=8.5)
    add_body_p(doc, "**Methodology & Assumption Disclosures:** All historical financial figures are sourced directly from UnitedHealth Group Incorporated's audited SEC filings (CIK 0000731766: FY2024 Form 10-K, FY2025 Form 10-K, Q1–Q3 2026 Forms 10-Q, 2026 DEF 14A, and Forms 8-K) and verified market feeds (yfinance) as of November 27–30, 2026. All forward projections (FY2026E–FY2030E), WACC parameters, scenario probabilities, peer multiple applications, and sum-of-the-parts multiples represent explicit analyst estimates ([ASSUMPTION]). GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF UFCF. In strict accordance with managed care accounting discipline, only Parent / Non-Regulated Unrestricted Cash ($1,200M per Q3 2026 Form 10-Q, p. 24) is deducted in the Enterprise-to-Equity valuation bridge, excluding $85.4B of regulated insurance subsidiary float.", size=8.5)
    add_body_p(doc, "**Standardized Rating Definitions:** BUY = 12-Month Expected Price Return >= +15.0%; HOLD = -10.0% to +15.0%; SELL = <= -10.0%. Analyst Sign-Off: ___________________________  Date: _______________", size=8.5)

    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX cleanly: {OUT_DOCX}")


if __name__ == "__main__":
    build_docx()
