#!/usr/bin/env python3
"""
Assemble Citigroup Inc. (NYSE: C) Institutional Initiating Coverage Report (.docx)
Reads 100% of financial & valuation tables directly from the LibreOffice-recalculated
C_Financial_Model_2026-11-30.xlsx (data_only=True) and embeds all 22 high-res PNG charts.
"""

import json
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

MODEL_XLSX = Path("research/companies/C/models/C_Financial_Model_2026-11-30.xlsx")
DATA_DIR   = Path("research/companies/C/data")
CHARTS_DIR = Path("research/companies/C/reports/charts")
OUT_DOCX   = Path("research/companies/C/reports/C_Initiation_Report_2026-11-30.docx")

# Institutional Palette
HEX_NAVY   = "1F4E79"
HEX_DARK   = "102A43"
HEX_HDR    = "D9E1F2"
HEX_SUB    = "EDF2F8"
HEX_TOTAL  = "BDD7EE"
HEX_ALT    = "F8FAFC"
HEX_BORDER = "CBD5E1"
HEX_WARN   = "FFF3CD"
HEX_GREEN  = "1B5E20"

RGB_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK  = RGBColor(0x10, 0x2A, 0x43)
RGB_TEXT  = RGBColor(0x1F, 0x29, 0x37)
RGB_MUTED = RGBColor(0x55, 0x55, 0x55)
RGB_GREEN = RGBColor(0x1B, 0x5E, 0x20)
RGB_RED   = RGBColor(0xB0, 0x3A, 0x2E)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Citigroup Inc. (NYSE: C) Initiating Coverage  |  Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(7.5)
    r1.font.color.rgb = RGB_MUTED
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
    p._p.append(fld)


def add_heading_bar(doc, text, space_before=10):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.3)
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, HEX_NAVY)
    set_cell_margins(cell, top=65, bottom=65, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = RGB_WHITE
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)
    sp.paragraph_format.keep_with_next = True


def add_subhead(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body(doc, text, bold_prefix=None, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(9.3)
        rb.font.bold = True
        rb.font.color.rgb = RGB_DARK
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.3)
    r.font.color.rgb = RGB_TEXT
    return p


def add_bullet(doc, lead, body_text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run("■  ")
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(8.5)
    r_sym.font.color.rgb = RGB_NAVY
    r_lead = p.add_run(lead + " ")
    r_lead.font.name = "Calibri"
    r_lead.font.size = Pt(9.2)
    r_lead.font.bold = True
    r_lead.font.color.rgb = RGB_DARK
    r_txt = p.add_run(body_text)
    r_txt.font.name = "Calibri"
    r_txt.font.size = Pt(9.2)
    r_txt.font.color.rgb = RGB_TEXT
    return p


def add_styled_table(doc, headers, rows, col_widths, right_align_cols=None, bold_rows=None, total_rows=None, font_size=8.0, footnote=None):
    right_align_cols = set(right_align_cols or [])
    bold_rows = set(bold_rows or [])
    total_rows = set(total_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        fill = HEX_TOTAL if is_tot else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = RGB_DARK if is_bld else RGB_TEXT

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(5)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.5)
        rf.font.italic = True
        rf.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)


def add_chart(doc, fname, caption, width_in=5.95):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(CHARTS_DIR / fname), width=Inches(width_in))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.0)
    rc.font.italic = True
    rc.font.color.rgb = RGB_MUTED


def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_d(v):
    if v is None: return "—"
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_p(v, dec=1):
    if v is None: return "—"
    return f"{v*100:.{dec}f}%"


def fmt_x(v):
    if v is None: return "—"
    return f"{v:.2f}x"


def main():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_r = wb["Revenue Model"]
    ws_i = wb["Income Statement"]
    ws_b = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_c = wb["RegCapital"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_p = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    s = json.loads((DATA_DIR / "model_summary.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.60)
        sec.right_margin = Inches(0.60)
        add_page_number_footer(sec)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.3)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    b_tbl.columns[0].width = Inches(7.3)
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, HEX_WARN)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGBColor(0x7D, 0x4E, 0x00)

    # Institutional Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    m_tbl.autofit = False
    m_tbl.columns[0].width = Inches(4.8)
    m_tbl.columns[1].width = Inches(2.5)
    c0, c1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    for c in (c0, c1):
        set_cell_shading(c, HEX_DARK)
        set_cell_margins(c, top=75, bottom=75, left=100, right=100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE  |  U.S. MONEY-CENTER BANKS\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(8.5); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    r0b = p0.add_run("Citigroup Inc. (NYSE: C)")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(18); r0b.font.bold = True; r0b.font.color.rgb = RGB_WHITE

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("November 30, 2026\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(9.5); r1a.font.bold = True; r1a.font.color.rgb = RGB_WHITE
    r1b = p1.add_run("[ANALYST NAME — REVIEW REQUIRED]\nSEC CIK: 0000831001")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.0); r1b.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # Headline Hook
    ph = doc.add_paragraph()
    ph.paragraph_format.space_before = Pt(6)
    ph.paragraph_format.space_after = Pt(4)
    rh = ph.add_run("Global G-SIB Transformation Crosses the RoTCE Inflection Point; Initiate at BUY with $143 Target")
    rh.font.name = "Calibri"; rh.font.size = Pt(12); rh.font.bold = True; rh.font.color.rgb = RGB_NAVY

    # Two-Column Page 1 Core Box: Left = 4 Quantified Bullets + Figure 1, Right = Rating & Market Data Sidebar
    g_tbl = doc.add_table(rows=1, cols=2)
    g_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    g_tbl.autofit = False
    g_tbl.columns[0].width = Inches(4.75)
    g_tbl.columns[1].width = Inches(2.55)
    left_c, right_c = g_tbl.cell(0, 0), g_tbl.cell(0, 1)
    set_cell_margins(left_c, top=20, bottom=20, left=0, right=90)
    set_cell_margins(right_c, top=55, bottom=55, left=80, right=80)
    set_cell_shading(right_c, HEX_SUB)

    # Populate Left Column: 4 crisp quantified bullets
    bullets_p1 = [
        ("Initiate at BUY / $143 Target (+22.1% Upside; +24.6% Total Return):",
         "Trading at 1.15x Q3 2026 TBV ($101.59) and 8.95x FY27E GAAP EPS ($13.09), Citigroup trades at a steep 49% P/TBV discount to U.S. bank peers (2.24x median) despite delivering 12.6% 9M26 RoTCE (+400 bps YoY) and 58.0% operating efficiency."),
        ("Services Is an Unrivaled 31.2% RoTCE Crown Jewel:",
         "Spanning 180+ jurisdictions with $1,037B average deposits (+16% YoY) and $35T AUC/AUA, Services generated $10.0B LTM net income—commanding $120B–$140B standalone value (~65%–70% of Citi's entire $198B market cap)."),
        ("Realignment & Cost-Out Drive Sustainable 12.4%–13.4% RoTCE:",
         "Q1 2026 integration of Retail Banking into Wealth lifted Wealth RoTCE +650 bps YoY to 14.3% ($38B 3Q26 NNIA), while standalone USCC onboarded the $7.2B American Airlines card portfolio (21.8% RoTCE). Efficiency glides from 71.7% (FY23) to 55.6% (FY31E)."),
        ("$30B Buyback Engine, Banamex Monetization & DTA Unlock:",
         "At 12.77% CET1 (+117 bps above 11.60% min; 3.6% SCB locked through 2027), $72.6B in FY27E–FY31E buybacks plus 49%-monetized Banamex IPO deconsolidation compound TBVPS at a 10.7% CAGR to $173.45."),
    ]
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(2)
    for idx_b, (ld, tx) in enumerate(bullets_p1):
        bp_i = lp if idx_b == 0 else left_c.add_paragraph()
        bp_i.paragraph_format.space_before = Pt(0)
        bp_i.paragraph_format.space_after = Pt(3.5)
        bp_i.paragraph_format.line_spacing = 1.07
        r_s = bp_i.add_run("■ ")
        r_s.font.name = "Calibri"; r_s.font.size = Pt(8); r_s.font.color.rgb = RGB_NAVY
        r_l = bp_i.add_run(ld + " ")
        r_l.font.name = "Calibri"; r_l.font.size = Pt(8.5); r_l.font.bold = True; r_l.font.color.rgb = RGB_DARK
        r_t = bp_i.add_run(tx)
        r_t.font.name = "Calibri"; r_t.font.size = Pt(8.4); r_t.font.color.rgb = RGB_TEXT

    # Embed compact Figure 1 right below bullets on Page 1
    p_fig1 = left_c.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(3); p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_performance_indexed.png"), width=Inches(4.55))
    p_f1c = left_c.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_after = Pt(0)
    rf1 = p_f1c.add_run("Figure 1: 5-Yr Indexed Return vs. S&P 500, XLF & KBE (Yahoo Finance, 2026-11-30)")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.2); rf1.font.italic = True; rf1.font.color.rgb = RGB_MUTED

    # Populate Right Column: Institutional Rating & Market Data Box
    rp0 = right_c.paragraphs[0]
    rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp0.paragraph_format.space_after = Pt(4)
    rr1 = rp0.add_run("RATING: BUY\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = RGB_GREEN
    rr2 = rp0.add_run("12-Month Target Price: $143.00\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(10.5); rr2.font.bold = True; rr2.font.color.rgb = RGB_NAVY
    rr3 = rp0.add_run("Current Price: $117.12  |  Upside: +22.1%")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.bold = True; rr3.font.color.rgb = RGB_DARK

    kv_pairs = [
        ("Market Anchor Date", "Nov 30, 2026"),
        ("52-Week Range", "$102.01 – $147.96"),
        ("Diluted Shares / Basic", "1,690.4M / 1,655.2M"),
        ("Diluted Market Cap", "$198.0B ($193.9B Basic)"),
        ("3Q26 BVPS / TBVPS", "$115.61 / $101.59"),
        ("Spot P/TBV (3Q26)", "1.15x (1.02x FY27E)"),
        ("FY27E GAAP P/E (Spot)", "8.95x ($13.09 EPS)"),
        ("Target P/TBV / P/E (FY27E)", "1.25x / 10.92x"),
        ("Indicated Div. / FY27E Yield", "$2.68 / 2.5%"),
        ("Expected 12M Total Return", "+24.6%"),
        ("3Q26 Standardized CET1", "12.77% (vs 11.6% Min)"),
        ("CAPM Cost of Equity (Ke)", "10.64% (Rf 4.92%)"),
        ("Bear / Base / Bull Target", "$87.09 / $143.05 / $202.75"),
        ("Prob-Weighted EV (20/60/20)", "$143.80 (+22.8%)"),
    ]
    for k, v in kv_pairs:
        pk = right_c.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(2.2)
        pk.paragraph_format.line_spacing = 1.02
        rk = pk.add_run(f"{k}: ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.9); rk.font.bold = True; rk.font.color.rgb = RGB_DARK
        rv = pk.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(7.9); rv.font.color.rgb = RGB_TEXT

    # Page 1 Bottom: Compact Financial Summary Table (Live from Excel!)
    sp_p1 = doc.add_paragraph(); sp_p1.paragraph_format.space_after = Pt(3)
    cols_p1 = ["B", "C", "D", "F", "G", "H", "K"]
    fin_sum_rows = [
        ["Total Net Revenues ($M)"] + [fmt_m(ws_i[f"{c}14"].value) for c in cols_p1],
        ["Operating Expenses ($M)"] + [fmt_m(ws_i[f"{c}22"].value) for c in cols_p1],
        ["Efficiency Ratio (%)"] + [fmt_p(ws_i[f"{c}25"].value) for c in cols_p1],
        ["Provision for Credit Losses ($M)"] + [fmt_m(ws_i[f"{c}28"].value) for c in cols_p1],
        ["Net Income — GAAP ($M)"] + [fmt_m(ws_i[f"{c}34"].value) for c in cols_p1],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_d(ws_i[f"{c}40"].value) for c in cols_p1],
        ["RoTCE (%)"] + [fmt_p(ws_i[f"{c}43"].value) for c in cols_p1],
        ["TBVPS ($/sh)"] + [fmt_d(ws_b[f"{c}45"].value) for c in cols_p1],
        ["Standardized CET1 Ratio (%)"] + [fmt_p(ws_c[f"{c}8"].value, 2) for c in cols_p1],
    ]
    add_styled_table(
        doc,
        ["Summary Bank Financials", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY31E"],
        fin_sum_rows,
        [2.05, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        right_align_cols={1,2,3,4,5,6,7},
        bold_rows={4, 5, 6, 7},
        total_rows={5, 6},
        font_size=7.7,
        footnote="Source: Citigroup FY2025 10-K, Q3 2026 10-Q, and LibreOffice-recalculated Analyst Model (C_Financial_Model_2026-11-30.xlsx). SBC strictly expensed."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, TRANSFORMATION MILESTONES & CATALYSTS
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RE-RATING CATALYSTS")
    add_body(
        doc,
        "We initiate coverage of Citigroup Inc. (NYSE: C) with a BUY rating and a 12-Month Target Price of $143.00, representing +22.1% price appreciation from the November 30, 2026 closing price of $117.12 and +24.6% total expected return including a 2.5% forward dividend yield ($2.89 FY2027E DPS). After five years of heavy restructuring, regulatory remediation, and divestitures under Chair and CEO Jane Fraser, Citigroup's financial results in 2026 provide unmistakable proof that its transformation has crossed from cost-heavy restructuring into durable, high-return earnings compounding."
    )
    add_body(
        doc,
        "In the first nine months of 2026, Citigroup generated $73,244 million in net revenues (+12% YoY), held operating expense growth to just +3% YoY ($42,478 million), and expanded GAAP net income by +42% YoY to $16,861 million ($9.07 diluted EPS, +57% YoY). Consolidated Return on Tangible Common Equity (RoTCE) reached 12.6% in 9M 2026 (+400 bps YoY)—already exceeding management's prior 10%–11% medium-term target—while operating efficiency improved to 58.0% (58.5% in Q3 2026), outperforming the 61.9% U.S. bank peer median by nearly 400 bps. Despite this operational breakthrough, Citigroup shares trade at just 1.15x Q3 2026 tangible book value ($101.59) and 8.95x our FY2027E GAAP diluted EPS ($13.09), pricing the franchise as if its historical sub-cost-of-equity returns were permanent."
    )

    add_subhead(doc, "Five Pillars Underpinning Our BUY Rating")
    add_bullet(doc, "Pillar 1 — Services Is a 31% RoTCE Global Cross-Border Moat Mispriced Inside a 1.15x TBV Conglomerate:",
               "Treasury & Trade Solutions (TTS) and Securities Services operate licensed clearing, liquidity, and custody rails across 180+ jurisdictions, holding $1,037B of sticky average operating deposits (+16% YoY) and $35 trillion in AUC/AUA (+16% YoY). Generating $10.0B in LTM net income and 31.2% RoTCE in Q3 2026, Services alone justifies $120B–$140B of standalone value (~65%–70% of Citigroup's $198B diluted market capitalization).")
    add_bullet(doc, "Pillar 2 — Structural Efficiency Glide ('Small-t Transition') Drives Multi-Year Positive Operating Leverage:",
               "With more than 80% of transformation programs at or near target state and the OCC's December 11, 2025 termination of its July 2024 Consent Order amendment (OCC AA-ENF-2025-64), peak remediation spend is rolling off into automated BAU controls. Having compressed efficiency from 71.7% (FY23) to 58.0% (9M26), our Base Case conservatively models -65 bps annual efficiency improvement to 55.6% by FY2031E, driving 13.3% GAAP EPS CAGR (FY26E–FY31E).")
    add_bullet(doc, "Pillar 3 — Q1 2026 Segment Realignment Accelerates Wealth & Standalone USCC Returns:",
               "Transferring U.S. Retail Banking into Wealth (under former Merrill Lynch head Andy Sieg) created a high-velocity deposit-to-investment-asset funnel: Wealth RoTCE surged +650 bps YoY to 14.3% in Q3 2026 on record $38B quarterly NNIA (+105% YoY). Concurrently, standalone U.S. Consumer Cards (USCC) onboarded the exclusive $7.2B American Airlines co-branded card portfolio in Q2 2026, earning 21.8% RoTCE as U.S. card NCLs declined -5% YoY in 9M 2026.")
    add_bullet(doc, "Pillar 4 — $30 Billion Share Repurchase Engine & Disallowed DTA Unlock Drive 10.7% TBVPS CAGR:",
               "Backed by a 12.77% Standardized CET1 ratio (+117 bps above the 11.60% regulatory minimum, with the 3.6% SCB locked through December 31, 2027) and January 2026 eSLR relief (4.0% floor vs. 4.99% actual), Citi launched a $30 billion buyback plan in July 2026 and raised its quarterly dividend +12% to $0.67/sh. Cumulative FY27E–FY31E capital return of $96.5B ($72.6B buybacks + $23.9B dividends) alongside gradual CET1 release from ~$10.7B–$13.9B of disallowed DTAs shrinks common shares to 1,212M and compounds TBVPS to $173.45 by FY31E.")
    add_bullet(doc, "Pillar 5 — High-Visibility Catalysts: Banamex IPO Deconsolidation & 2020 Consent Order Exit:",
               "Following full exit from AO Citibank Russia (February 18, 2026) and completed sales of 49% of Grupo Financiero Banamex (25% to Fernando Chico Pardo; 24% to institutional investors for $2.77B in 9M26), a 2027 Banamex IPO deconsolidation and eventual termination of the open 2020 OCC/FRB Consent Orders represent concrete multiple re-rating catalysts toward Bank of America (1.49x P/TBV) and Wells Fargo (1.83x P/TBV).")

    add_chart(doc, "chart_02_price_52w_and_volume.png", "Figure 2: Citigroup Trailing 12-Month Share Price vs. 50/200-Day Moving Averages, $101.59 TBVPS & $143 Target Price.")

    add_subhead(doc, "Catalyst Calendar & Key Monitoring Milestones (2027–2028)")
    cat_rows = [
        ["Jan 2027", "Q4 / FY2026 Earnings & FY2027 Guidance", "Verify FY26 efficiency <60%, RoTCE >11.5%, Q4 Markets seasonality, and FY27 NII/expense outlook"],
        ["1H 2027", "Banamex IPO Launch & Deconsolidation", "Sell down below 50% voting ownership; deconsolidate $32B loans / $44B deposits and free ~$15B+ RWA/TCE"],
        ["Jun 2027", "CCAR 2027 Stress Test & Capital Update", "Validate SCB trajectory beyond Dec 2027 3.6% lock and $30B buyback pace (~$3B–$4B/qtr)"],
        ["2027–2028", "OCC / FRB 2020 Consent Order Reviews", "Supervisory closure of remaining 2020 orders; removes valuation overhang & unlocks BAU cost structure"],
        ["Quarterly", "Segment KPI & Credit Checkpoints", "Services RoTCE >28%–30%; Wealth NNIA >$20B/qtr & eff <72%; USCC NCLs <4.0%; Banking IB fee share"],
    ]
    add_styled_table(doc, ["Expected Timing", "Catalyst / Milestone", "Analytical Significance & KPIs to Watch"],
                     cat_rows, [1.05, 2.25, 4.0], font_size=8.0,
                     footnote="Source: Citigroup SEC Filings (Q3 2026 Form 10-Q), May 7, 2026 Investor Day, and Analyst Calendar.")

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101, TRANSFORMATION ARC & GOVERNANCE
    # =========================================================================
    add_heading_bar(doc, "2. COMPANY OVERVIEW, MULTI-YEAR TRANSFORMATION & LEADERSHIP")
    add_body(
        doc,
        "Chartered in 1812 as the City Bank of New York, Citigroup Inc. is a premier global financial services institution operating in more than 180 countries and jurisdictions with $2.94 trillion in total assets, $1.51 trillion in deposits, and $820 billion in gross loans as of September 30, 2026 (Q3 2026 Form 10-Q). Following the 1998 Citicorp-Travelers merger and severe 2008 Global Financial Crisis losses, Citigroup spent over a decade burdened by sub-scale international consumer branches, fragmented regional IT systems, and multi-layered matrix bureaucracy that culminated in October 2020 OCC and Federal Reserve Consent Orders ($400M civil penalty)."
    )
    add_body(
        doc,
        "Since assuming the CEO role in March 2021 (and Board Chair in October 2025), Jane Fraser has executed a decisive four-pillar restructuring: (1) exiting 14 international consumer markets—closing 10 Asia/EMEA divestitures, completing the sale of AO Citibank in Russia on February 18, 2026 (capital-neutral to CET1 upon $1.6B CTA release), and advancing the Poland consumer exit; (2) separating Grupo Financiero Banamex operationally in December 2024, divesting 25% to Mexican billionaire Fernando Chico Pardo in December 2025 (~$2.3B; $726M 3Q25 goodwill impairment) and an additional 24% to institutional investors in April/August 2026 ($2,767M cash proceeds), reducing Citi to 51% voting stock ahead of a planned IPO; (3) eliminating regional layers ('Project Bora Bora') to flatten from 13 to 8 management layers and realign into five accountable segments reporting directly to the CEO; and (4) investing billions in automated risk and data governance, earning the OCC's December 11, 2025 termination of its July 2024 Consent Order amendment."
    )

    add_subhead(doc, "Executive Leadership Team & Governance Alignment (2026 Proxy & Form 10-Q)")
    exec_rows = [
        ["Jane N. Fraser (58)", "Chair & CEO", "CEO Mar 2021; Chair Oct 2025; Citi since 2004", "Ex-McKinsey; led Global Consumer, LATAM & Private Bank. Architect of 5-segment overhaul; $30.6M performance option grant tied to stock price & RoTCE."],
        ["Gonzalo Luchetti (52)", "Chief Financial Officer", "Appointed Mar 2, 2026 (succeeded Mark Mason)", "Former Head of USPB; oversees $30B buyback execution, RWA/SCB optimization, and BAU efficiency transition. Mark Mason moved to Executive Vice Chair."],
        ["Viswas Raghavan (59)", "Head of Banking & EVC", "Joined 2024 from JPMorgan Chase", "Former JPM Head of Global IB; drove +18% 9M26 Banking revenue growth and FY25 share gains in Sponsors (+180 bps), LevFin (+100 bps) & M&A (+90 bps)."],
        ["Andy Sieg (58)", "Head of Wealth", "Joined 2023 from Bank of America", "Former President of Merrill Lynch Wealth; integrated Retail Banking into Wealth, cut efficiency from 104% to 75%, lifted RoTCE to 14.3% ($38B 3Q26 NNIA)."],
        ["Shahmir Khaliq (55)", "Head of Services", "Long-tenured global TTS veteran", "Leads TTS & Securities Services across 180+ countries; delivered record $6.6B 3Q26 revenue and 31.2% RoTCE on $1.04T average deposits."],
        ["Andrew Morton (64)", "Head of Markets", "Global Markets veteran", "Leads FICC & Equities S&T; scaled Equities Prime balances +50% in FY25 and >40% YoY in 3Q26 while maintaining disciplined $129M avg 1-day VaR."],
        ["Pam Habner (60)", "Head of U.S. Consumer Cards", "Joined Citi 2020", "Leads standalone USCC (Branded Cards & Retail Services); executed Q2 2026 onboarding of $7.2B exclusive American Airlines co-brand portfolio."],
        ["Nicole Giles (54)", "Controller & CAO", "Joined Feb 2025 from JPMorgan Chase", "30-year JPM veteran (former CIB CFO & Controller); bolsters financial reporting controls & Consent Order data remediation."],
    ]
    add_styled_table(doc, ["Executive (Age)", "Title", "Tenure / Transition", "Background & Transformation Mandate"],
                     exec_rows, [1.4, 1.25, 1.55, 3.1], font_size=7.8,
                     footnote="Source: Citigroup FY2025 Form 10-K (filed 2026-02-20), 2026 DEF 14A Proxy (2026-04-02), and Q3 2026 Form 10-Q (2026-11-05).")

    add_body(
        doc,
        "At its May 7, 2026 Investor Day, management raised its multi-year profitability roadmap to ~11%–13% RoTCE across FY2027–FY2028 and 14%–15% RoTCE across FY2029–FY2031, anchored by ~60% FY2026 operating efficiency (beaten YTD at 58.0%), Wealth scaling above 20% RoTCE, and Services sustaining industry-leading returns. Governance oversight is reinforced by Lead Independent Director John C. Dugan (former Comptroller of the Currency) and the October 21, 2026 election of former PwC Vice Chairman/COO James Flanagan to the Audit Committee and Citibank, N.A. Board (Form 8-K, 2026-10-22)."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FIVE-SEGMENT DEEP DIVE & GEOGRAPHIC FOOTPRINT
    # =========================================================================
    add_heading_bar(doc, "3. FIVE REPORTABLE OPERATING SEGMENTS & GLOBAL FOOTPRINT")
    add_body(
        doc,
        "Effective Q1 2026 (Form 8-K Exhibit 99.1, April 3, 2026), Citigroup transferred its U.S. Retail Banking business from USPB into Wealth, renamed the remaining card franchise U.S. Consumer Cards (USCC), and updated internal TCE allocations across Services, Markets, and Banking (eliminating legacy corporate lending revenue-sharing allocations). All historical and projected segment figures in our model reconcile exactly ($0.00 variance) to Consolidated GAAP Net Revenues:"
    )

    # Segment Revenue Table (Extracted directly from Revenue Model tab!)
    seg_cols = ["B", "C", "D", "E", "F", "G", "H", "K"]
    seg_tbl_rows = [
        ["Services (TTS + Securities Services)"] + [fmt_m(ws_r[f"{c}6"].value) for c in seg_cols],
        ["Markets (FICC + Equities S&T)"] + [fmt_m(ws_r[f"{c}7"].value) for c in seg_cols],
        ["Banking (IB + Corporate Lending)"] + [fmt_m(ws_r[f"{c}8"].value) for c in seg_cols],
        ["Wealth (Citigold & Retail, Private Bank)"] + [fmt_m(ws_r[f"{c}9"].value) for c in seg_cols],
        ["U.S. Consumer Cards (USCC)"] + [fmt_m(ws_r[f"{c}10"].value) for c in seg_cols],
        ["Total Five Core Operating Segments"] + [fmt_m(ws_r[f"{c}11"].value) for c in seg_cols],
        ["All Other — Managed Basis (Banamex/Corp)"] + [fmt_m(ws_r[f"{c}12"].value) for c in seg_cols],
        ["Divestiture Reconciling Items"] + [fmt_m(ws_r[f"{c}13"].value) for c in seg_cols],
        ["Total Consolidated Net Revenues ($M)"] + [fmt_m(ws_r[f"{c}14"].value) for c in seg_cols],
        ["YoY Consolidated Revenue Growth (%)"] + ["—"] + [fmt_p(ws_r[f"{c}17"].value) for c in seg_cols[1:]],
    ]
    add_styled_table(
        doc,
        ["Segment Net Revenues ($M, Recast 2026)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY31E"],
        seg_tbl_rows,
        [2.26, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        right_align_cols={1,2,3,4,5,6,7,8},
        bold_rows={5, 8},
        total_rows={8},
        font_size=7.4,
        footnote="Source: April 3, 2026 Recast 5-Year Supplement, Q3 2026 Form 10-Q, and Analyst Base Case Model (Revenue Model tab)."
    )

    add_chart(doc, "chart_03_revenue_by_segment.png", "Figure 3: Consolidated Net Revenues by 5 Reportable Segments + All Other (FY2023A–FY2031E Base Case).")
    add_chart(doc, "chart_08_segment_rotce_vs_tce.png", "Figure 4: Q3 2026 Segment RoTCE vs. Allocated Average TCE — All 5 Core Segments Exceed Cost of Equity (10.64%).")

    add_subhead(doc, "3.1 Services (27% of LTM Revenue | 31.2% Q3 2026 RoTCE | $33.5B Alloc. TCE)")
    add_body(
        doc,
        "Services—comprising Treasury & Trade Solutions (TTS, $4.9B 3Q26 revenue, +16% YoY) and Securities Services ($1.7B 3Q26 revenue, +13% YoY)—is the crown jewel of Citigroup. Serving >85% of the Fortune 500 across 180+ jurisdictions through proprietary Worldlink FX settlement and local-currency clearing rails, Services grew average operating deposits +16% YoY to $1,037 billion, average trade loans +14% YoY to $107 billion, cross-border payment value +10% YoY to $116 billion, and AUC/AUA +16% YoY to $35 trillion in Q3 2026. Running at an elite 45% efficiency ratio with negligible credit losses ($3M NCLs in 3Q26), Services generated $9,983M in LTM net income and 31.2% RoTCE. We conservatively model 6.0% annual Services revenue growth (FY27E–FY31E Base Case) to $34.3B by FY2031E [ASSUMPTION]."
    )
    add_chart(doc, "chart_09_services_crown_jewel.png", "Figure 5: Services Crown Jewel — Compounding Revenue, Earnings & >30% RoTCE Trajectory (FY2021A–FY2027E).")

    add_subhead(doc, "3.2 Markets (27% of LTM Revenue | 12.3%–17.0% RoTCE) & Banking (8% | 19.4% RoTCE)")
    add_body(
        doc,
        "Markets combines Citi's top-two global Fixed Income franchise ($4,386M in 3Q26, +4% YoY; Spread Products +13%) with a rapidly expanding Equities franchise ($1,727M in 3Q26, +14% YoY) fueled by >40% YoY Prime Brokerage balance growth. LTM revenue reached $24,975M ($7,632M net income) on $56.4B allocated TCE, with disciplined risk-taking ($129M avg 1-day VaR). In Banking, Viswas Raghavan's senior talent upgrades drove +18% YoY revenue growth in 9M 2026 ($5,430M) and a 76% YoY surge in 9M net income ($1,032M), elevating Q3 2026 RoTCE to 19.4% on streamlined $7.8B allocated TCE. We forecast conservative 2.0% annual Markets growth and 5.5% annual Banking growth in our Base Case [ASSUMPTION]."
    )
    add_chart(doc, "chart_12_markets_and_banking_cycle.png", "Figure 6: Markets (FICC/Equities Prime) & Banking (IB/Corp Lending) Revenue Recovery (FY2021A–FY2027E).")

    add_subhead(doc, "3.3 Wealth (13% of LTM Revenue | 14.3% RoTCE) & U.S. Consumer Cards (20% | 21.8% RoTCE)")
    add_body(
        doc,
        "Integrating U.S. Retail Banking into Wealth (Citigold & Retail Banking, Private Bank, Wealth at Work) transformed segment economics under Andy Sieg: 9M 2026 revenue grew +13% YoY ($9,511M) while operating expenses rose only +2% ($7,230M), compressing efficiency from 104% (FY23) to 75% (3Q26) and nearly doubling net income (+82% YoY to $1,600M; 3Q26 RoTCE 14.3%, +650 bps YoY). Record Q3 2026 Net New Investment Assets of $38B (+105% YoY) lifted client investment assets +15% YoY to $759B ($1,388B total client balances), creating a clear runway toward management's >20% RoTCE goal. In standalone USCC, onboarding the $7.2B exclusive American Airlines card portfolio in Q2 2026 expanded average loans +6% YoY to $181B and quarterly card spend +11% YoY to $175B; critically, USCC net credit losses declined -5% YoY in 9M 2026 ($5,262M) as card delinquencies stabilized, sustaining 21.8% RoTCE at a 36% efficiency ratio."
    )
    add_chart(doc, "chart_10_wealth_turnaround.png", "Figure 7: Wealth Turnaround (incl. Retail Banking) — Efficiency Compression (104% to 75%) & Earnings Breakout.")
    add_chart(doc, "chart_11_uscc_cards_economics.png", "Figure 8: U.S. Consumer Cards (USCC) — AA Portfolio Scale, NCL Rate Stabilization & >21% RoTCE.")

    add_subhead(doc, "3.4 All Other / Banamex Deconsolidation & Global Geographic Diversification")
    add_body(
        doc,
        "All Other (Managed Basis) remains the primary RoTCE drag ($39.3B allocated TCE; $(2,372)M 9M26 net loss including $413M Banamex NCI), but expenses fell -14% YoY in Q3 2026 as transformation and Asia/Russia exit costs receded. With 49% of Banamex already monetized (25% Fernando Chico Pardo; 24% institutional investors), a planned 2027 Banamex IPO deconsolidation will unlock capital and narrow All Other revenue by -12% annually in our Base Case [ASSUMPTION]. Geographically, Citigroup's FY2025 revenue split is uniquely balanced between North America ($44.0B, 51.6%) and International ($42.3B, 49.6% across Europe 16%, LATAM 7%, UK 6%, JANA 6%, Asia South 4%, and MEA 3%), insulating earnings against purely domestic U.S. credit cycles."
    )
    add_chart(doc, "chart_04_geographic_revenue_mix.png", "Figure 9: Citigroup Global Geographic Revenue Distribution & 6 International Clusters (FY2025 Form 10-K).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: INTEGRATED 3-STATEMENT BANK MODEL & REGULATORY CAPITAL
    # =========================================================================
    add_heading_bar(doc, "4. INTEGRATED BANK FINANCIAL MODEL, PROJECTIONS & REGULATORY CAPITAL")
    add_body(
        doc,
        "Our 10-tab integrated bank financial model (C_Financial_Model_2026-11-30.xlsx; 1,388 live formulas, 0 errors, exact 0.00 Balance Sheet and Cash Flow checks across Bear, Base, and Bull scenarios) projects Citigroup's P&L, Balance Sheet, Cash Flows, and Basel III Standardized Capital through FY2031E. Stock-Based Compensation ($2,259M in FY2025; modeled at 2.5% of net revenues) is strictly expensed inside Compensation & Benefits."
    )

    add_subhead(doc, "4.1 Consolidated Bank Income Statement (FY2023A–FY2031E Base Case)")
    is_cols = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
    is_tbl_rows = [
        ["Net Interest Income (NII)"] + [fmt_m(ws_i[f"{c}8"].value) for c in is_cols],
        ["Non-Interest Revenues (NIR)"] + [fmt_m(ws_i[f"{c}13"].value) for c in is_cols],
        ["Total Net Revenues ($M)"] + [fmt_m(ws_i[f"{c}14"].value) for c in is_cols],
        ["Total Operating Expenses (incl. SBC)"] + [fmt_m(ws_i[f"{c}22"].value) for c in is_cols],
        ["Pre-Provision Net Revenue (PPNR)"] + [fmt_m(ws_i[f"{c}23"].value) for c in is_cols],
        ["Operating Efficiency Ratio (%)"] + [fmt_p(ws_i[f"{c}25"].value) for c in is_cols],
        ["Provision for Credit Losses & PBC"] + [fmt_m(ws_i[f"{c}28"].value) for c in is_cols],
        ["Pre-Tax Income ($M)"] + [fmt_m(ws_i[f"{c}29"].value) for c in is_cols],
        ["Income Tax Expense (Effective Rate)"] + [fmt_m(ws_i[f"{c}30"].value) for c in is_cols],
        ["Noncontrolling Interests (NCI)"] + [fmt_m(ws_i[f"{c}33"].value) for c in is_cols],
        ["Net Income — GAAP ($M)"] + [fmt_m(ws_i[f"{c}34"].value) for c in is_cols],
        ["Preferred Stock Dividends"] + [fmt_m(ws_i[f"{c}35"].value) for c in is_cols],
        ["Common Stockholders' Earnings ($M)"] + [fmt_m(ws_i[f"{c}36"].value) for c in is_cols],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{ws_i[f'{c}39'].value:,.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_d(ws_i[f"{c}40"].value) for c in is_cols],
        ["Common Dividends Per Share ($/sh)"] + [fmt_d(ws_i[f"{c}41"].value) for c in is_cols],
        ["Return on Tangible Common Equity"] + [fmt_p(ws_i[f"{c}43"].value) for c in is_cols],
    ]
    add_styled_table(
        doc,
        ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM3Q", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
        is_tbl_rows,
        [1.90] + [0.54]*10,
        right_align_cols=set(range(1, 11)),
        bold_rows={2, 4, 5, 10, 12, 14, 16},
        total_rows={2, 10, 14, 16},
        font_size=6.9,
        footnote="Source: Citigroup FY2025 10-K, Q3 2026 10-Q, and LibreOffice-recalculated Analyst Model (Income Statement tab). Base Case projections [ASSUMPTION]."
    )

    add_chart(doc, "chart_05_nii_vs_nir_trajectory.png", "Figure 10: Consolidated NII vs. Non-Interest Revenue Mix & Net Interest Margin (FY2023A–FY2031E).")
    add_chart(doc, "chart_06_efficiency_ratio_and_ppnr.png", "Figure 11: Transformation Operating Leverage — OpEx, PPNR & Efficiency Ratio Glide to 55.6%.")
    add_chart(doc, "chart_07_rotce_inflection_path.png", "Figure 12: RoTCE & RoCE Inflection Crossing Above CAPM Cost of Equity (Ke = 10.64%) in FY2026E.")

    add_subhead(doc, "4.2 Key Projection Assumptions (Base Case Drivers)")
    add_body(
        doc,
        "Our FY2026E anchor ($95,874M revenue, $56,418M OpEx, $21,120M GAAP net income, $11.38 diluted EPS, 11.7% RoTCE) builds directly from verified 9M 2026 actuals ($73,244M revenue, $9.07 EPS) plus a seasonally moderated Q4 2026E Markets print. From FY2027E through FY2031E, we model disciplined 3.6% consolidated revenue CAGR (Services +6.0%, Wealth +6.5%, Banking +5.5%, USCC +3.5%, Markets +2.0%, All Other -12.0%), -65 bps annual efficiency improvement to 55.6%, normalized credit provisions of 128 bps of average loans ($10.8B–$12.8B/yr), a 24.0% effective tax rate, and 3.2% annual Standardized RWA growth [ASSUMPTION]. Importantly, our FY2027E GAAP diluted EPS ($13.09) aligns virtually identically with Yahoo Finance Street consensus ($13.06), and our FY27E–FY28E RoTCE (12.4%–12.7%) sits squarely within management's May 2026 Investor Day range (11%–13%), while our FY31E RoTCE (13.4%) remains conservative relative to management's 14%–15% aspiration."
    )

    add_chart(doc, "chart_13_credit_provision_and_acll.png", "Figure 13: Credit Provision Trajectory & Normalized Credit Cost (~125–128 bps of Gross Loans).")

    add_subhead(doc, "4.3 Consolidated Balance Sheet, Basel III Capital & $30B Capital Return Engine")
    bs_cols = ["B", "C", "D", "E", "F", "G", "H", "K"]
    bs_tbl_rows = [
        ["Cash & Deposits with Banks ($M)"] + [fmt_m(ws_b[f"{c}8"].value) for c in bs_cols],
        ["Total Investments (AFS/HTM/Eq.)"] + [fmt_m(ws_b[f"{c}12"].value) for c in bs_cols],
        ["Gross Loans, Net of Unearned"] + [fmt_m(ws_b[f"{c}14"].value) for c in bs_cols],
        ["Allowance for Credit Losses (ACLL)"] + [fmt_m(ws_b[f"{c}15"].value) for c in bs_cols],
        ["Total Assets ($M)"] + [fmt_m(ws_b[f"{c}21"].value) for c in bs_cols],
        ["Total Deposits ($M)"] + [fmt_m(ws_b[f"{c}26"].value) for c in bs_cols],
        ["Long-Term Debt ($M)"] + [fmt_m(ws_b[f"{c}31"].value) for c in bs_cols],
        ["Total Common Equity ($M)"] + [fmt_m(ws_b[f"{c}37"].value) for c in bs_cols],
        ["Tangible Common Equity (TCE, $M)"] + [fmt_m(ws_b[f"{c}43"].value) for c in bs_cols],
        ["EOP Basic Common Shares (M)"] + [f"{ws_b[f'{c}42'].value:,.1f}" for c in bs_cols],
        ["Book Value Per Share (BVPS, $)"] + [fmt_d(ws_b[f"{c}44"].value) for c in bs_cols],
        ["Tangible Book Value Per Share ($)"] + [fmt_d(ws_b[f"{c}45"].value) for c in bs_cols],
        ["Standardized RWA ($M)"] + [fmt_m(ws_c[f"{c}6"].value) for c in bs_cols],
        ["Standardized CET1 Capital ($M)"] + [fmt_m(ws_c[f"{c}7"].value) for c in bs_cols],
        ["Standardized CET1 Ratio (%)"] + [fmt_p(ws_c[f"{c}8"].value, 2) for c in bs_cols],
        ["Common Dividends + Buybacks ($M)"] + [fmt_m(ws_c[f"{c}19"].value) for c in bs_cols],
        ["Balance Sheet Check (A - L - E)"] + [f"{ws_b[f'{c}40'].value:.2f}" for c in bs_cols],
    ]
    add_styled_table(
        doc,
        ["Balance Sheet & Capital ($M)", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY31E"],
        bs_tbl_rows,
        [2.10] + [0.65]*8,
        right_align_cols={1,2,3,4,5,6,7,8},
        bold_rows={4, 5, 8, 11, 14, 15, 16},
        total_rows={4, 11, 14, 16},
        font_size=7.3,
        footnote="Source: Citigroup FY2025 10-K, Q3 2026 10-Q, and LibreOffice-recalculated Analyst Model (Balance Sheet & RegCapital tabs). BS Check = 0.00 every period."
    )

    add_chart(doc, "chart_14_balance_sheet_composition.png", "Figure 14: Citigroup $2.94 Trillion Balance Sheet Architecture & 54.5% Loan-to-Deposit Ratio (3Q26).")
    add_chart(doc, "chart_15_cet1_capital_and_rwa.png", "Figure 15: Basel III Standardized CET1 Ratio vs. 11.60% Regulatory Min & 12.25% Base Target Floor.")
    add_chart(doc, "chart_16_capital_return_and_share_shrink.png", "Figure 16: $30B Capital Return Engine — $96.5B Cumulative FY27E–FY31E Payouts & -36% Share Retirement.")
    add_chart(doc, "chart_17_tbvps_and_eps_compounding.png", "Figure 17: Per-Share Compounding — TBVPS (10.7% CAGR) & GAAP Diluted EPS (13.3% CAGR, FY26E–FY31E).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 5: 100% EQUITY-LEVEL BANK VALUATION & SCENARIO ANALYSIS
    # =========================================================================
    add_heading_bar(doc, "5. 100% EQUITY-LEVEL BANK VALUATION & SCENARIO ANALYSIS")
    add_body(
        doc,
        "Consistent with institutional banking standards, Citigroup is valued exclusively at the Common Equity Level using a CAPM Cost of Common Equity (Ke) of 10.64%—computed from the live November 30, 2026 U.S. 10-Year Treasury yield (4.923%), Blume-adjusted 5-year monthly equity beta (1.143x, from 1.214x raw 60-month beta vs. S&P 500), and a 5.00% U.S. Equity Risk Premium. Corporate WACC, Unlevered Free Cash Flow, and industrial EV/EBITDA are strictly excluded because deposits and wholesale funding are core banking raw materials whose interest cost is already netted in NII."
    )

    add_subhead(doc, "5.1 Model 1: Excess-Capital Equity DDM (40% Weight — $148.72/sh) & Model 2: Residual Income (30% — $139.18/sh)")
    add_body(
        doc,
        "In Model 1 (Excess-Capital Equity DDM), explicit FY2027E–FY2031E Distributable Equity Cash Flows (GAAP Common Earnings minus capital retained for 3.2% annual RWA growth at our prudent 12.25% Base Case CET1 floor, totaling $96.5B) are discounted at Ke = 10.64% on a strict End-of-Year (EOY t = 1..5) basis ($71.0B PV). Adding EOY-discounted Gordon Growth Terminal Value at g = 2.75% ($173.3B PV; 68.9% of equity value, implying 10.42x exit P/E) plus FY2026E Initial Excess CET1 above the 12.25% floor ($7.1B) produces Total Implied Common Equity Value of $251.4B, or $148.72 per diluted share (1,690.4M TSM shares). Cross-checking terminal value with a 10.5x Exit P/E yields $149.52/sh (within 50 bps). Model 2 (Residual Income) anchors directly to FY2026E Tangible Common Equity ($169.8B, or 72.2% of value!) plus PV of explicit excess returns ($17.3B) and continuing residual income ($48.2B), yielding $235.3B or $139.18/sh."
    )

    add_chart(doc, "chart_20_ddm_and_ri_value_bridge.png", "Figure 18: Intrinsic Value Decomposition — Excess-Capital Equity DDM ($148.72) vs. Residual Income ($139.18).")

    # 5x5 Sensitivity Table (Live from DCF!B59:F63)
    add_subhead(doc, "5.2 Excess-Capital Equity DDM 5×5 Sensitivity Table (Ke vs. Terminal Growth g)")
    sens_hdrs = ["Cost of Equity (Ke) \\ g"] + [f"{ws_d[f'{col}58'].value*100:.2f}%" for col in ["B","C","D","E","F"]]
    sens_rows = []
    for r in range(59, 64):
        lbl = f"{ws_d[f'A{r}'].value*100:.2f}%" + (" (Base)" if r == 61 else "")
        sens_rows.append([lbl] + [fmt_d(ws_d[f"{col}{r}"].value) for col in ["B","C","D","E","F"]])
    add_styled_table(
        doc, sens_hdrs, sens_rows, [1.80, 1.10, 1.10, 1.10, 1.10, 1.10],
        right_align_cols={1,2,3,4,5}, bold_rows={2}, total_rows={2}, font_size=8.2,
        footnote="Source: C_Financial_Model_2026-11-30.xlsx (DCF!B59:F63 live Excel formulas; zero What-If Data Tables). Center cell ($148.72) matches Base DDM exactly ($0.00 diff)."
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19: Excess-Capital Equity DDM 5×5 Sensitivity Heatmap (Ke 9.64%–11.64% vs. g 1.75%–3.75%; Spot = $117.12).")

    add_subhead(doc, "5.3 U.S. Bank Peer Comps, Justified P/TBV Regression (15% — $141.29/sh) & Forward P/E (15% — $137.45/sh)")
    comp_rows = []
    for r in range(6, 16):
        comp_rows.append([
            ws_p[f"A{r}"].value,
            fmt_d(ws_p[f"C{r}"].value),
            f"${ws_p[f'E{r}'].value/1000:,.1f}B",
            fmt_d(ws_p[f"F{r}"].value),
            fmt_x(ws_p[f"J{r}"].value),
            fmt_p(ws_p[f"H{r}"].value),
            fmt_p(ws_p[f"I{r}"].value),
            fmt_x(ws_p[f"L{r}"].value),
            fmt_p(ws_p[f"M{r}"].value),
        ])
    comp_rows.append([
        "Peer Median (10 U.S. Banks)", "—", "—", "—",
        fmt_x(ws_p["J19"].value), fmt_p(ws_p["H19"].value), fmt_p(ws_p["I19"].value),
        fmt_x(ws_p["L19"].value), fmt_p(ws_p["M19"].value)
    ])
    comp_rows.append([
        "Citigroup Inc. (C) — Spot / FY27E",
        fmt_d(ws_p["C23"].value), f"${ws_p['E23'].value/1000:,.1f}B", fmt_d(ws_p["F23"].value),
        fmt_x(ws_p["J23"].value), fmt_p(ws_p["H23"].value), fmt_p(ws_p["I23"].value),
        fmt_x(ws_p["L23"].value), fmt_p(ws_p["M23"].value)
    ])
    add_styled_table(
        doc,
        ["Comparable Bank (Ticker)", "Price", "Mkt Cap", "TBVPS", "P/TBV", "RoTCE", "Eff. Ratio", "Fwd P/E", "Div Yld"],
        comp_rows,
        [2.05, 0.65, 0.72, 0.65, 0.63, 0.65, 0.67, 0.64, 0.64],
        right_align_cols={1,2,3,4,5,6,7,8},
        bold_rows={10, 11},
        total_rows={11},
        font_size=7.4,
        footnote="Source: Q3 2026 SEC Form 10-Q/10-K filings (LTM 3Q26) & Yahoo Finance 2026-11-30 closes (Comparable Companies tab). Citigroup RoTCE/Eff/Fwd P/E reflect FY27E Base Case."
    )

    add_body(
        doc,
        "Across our 10 verified U.S. bank peers, live OLS regression of P/TBV on RoTCE yields an R-squared of 86.0% (Slope = 16.07x, Intercept = -0.734x). Evaluating this peer line at Citigroup's FY2027E RoTCE (12.35%) implies 1.25x P/TBV, while theoretical Gordon Justified P/TBV ((12.35% - 2.75%) / (10.64% - 2.75%)) implies 1.22x P/TBV. Blending 50% OLS / 50% Gordon (1.23x) against FY2027E TBVPS ($114.51) produces $141.29/sh (range $116.65–$165.93). Applying a 9.5x / 10.5x / 11.5x Forward P/E multiple band (in line with the 10.43x peer median) to FY2027E GAAP EPS ($13.09) produces $137.45/sh (range $124.36–$150.54)."
    )
    add_chart(doc, "chart_18_peer_ptbv_vs_rotce_regression.png", "Figure 20: Peer Valuation Scatter — P/TBV vs. RoTCE OLS Regression (R² = 86.0%) Showing Citigroup Re-Rating Gap.")
    add_chart(doc, "chart_19_peer_forward_pe_and_efficiency.png", "Figure 21: Peer Benchmarking — Citigroup Trades Near Lowest Forward P/E Despite Beating Peer Median Efficiency.")

    add_subhead(doc, "5.4 Weighted Valuation Triangulation & Bear / Base / Bull Scenarios")
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            ws_v[f"A{r}"].value,
            fmt_p(ws_v[f"E{r}"].value, 0),
            fmt_d(ws_v[f"B{r}"].value),
            fmt_d(ws_v[f"C{r}"].value),
            fmt_d(ws_v[f"D{r}"].value),
            fmt_d(ws_v[f"F{r}"].value),
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology (100% Equity-Level)", "Weight", "Low ($)", "Base ($)", "High ($)", "Weighted ($)"],
        val_rows,
        [3.15, 0.70, 0.85, 0.85, 0.85, 0.90],
        right_align_cols={1,2,3,4,5},
        bold_rows={6},
        total_rows={6},
        font_size=7.9,
        footnote="Source: C_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded 12M Target = $143.00 (+22.1% price return; +24.6% total return; BUY)."
    )

    scen_rows = [
        ["Bear Case (Recession / 165bps Prov / 12.60% CET1)", "20%", fmt_d(ws_v["C27"].value), fmt_p(ws_v["D27"].value), fmt_d(ws_v["F27"].value), fmt_p(ws_v["F27"].value/117.12 - 1)],
        ["Base Case (Investor Day / 128bps Prov / 12.25% CET1)", "60%", fmt_d(ws_v["C28"].value), fmt_p(ws_v["D28"].value), fmt_d(ws_v["F28"].value), fmt_p(ws_v["F28"].value/117.12 - 1)],
        ["Bull Case (Consent Order Exit / 105bps / 11.85% CET1)", "20%", fmt_d(ws_v["C29"].value), fmt_p(ws_v["D29"].value), fmt_d(ws_v["F29"].value), fmt_p(ws_v["F29"].value/117.12 - 1)],
        ["Probability-Weighted Expected Value (20/60/20)", "100%", "—", "—", fmt_d(ws_v["G30"].value), fmt_p(ws_v["G30"].value/117.12 - 1)],
    ]
    add_styled_table(
        doc,
        ["Scenario Framework [ASSUMPTION]", "Prob.", "FY27E EPS", "FY27E RoTCE", "Target ($)", "vs. $117.12"],
        scen_rows,
        [2.95, 0.65, 0.90, 0.95, 0.95, 0.90],
        right_align_cols={1,2,3,4,5},
        bold_rows={1, 3},
        total_rows={3},
        font_size=7.9,
        footnote="Source: C_Financial_Model_2026-11-30.xlsx (evaluated across Cases 1, 2, and 3 via LibreOffice with BS Check = 0.00 in every case)."
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22: Citigroup Valuation Football Field & Bear / Base / Bull Scenario Range ($87.09 – $202.75).")

    doc.add_page_break()

    # =========================================================================
    # SECTION 6: RISK ASSESSMENT & DISCONFIRMING EVIDENCE
    # =========================================================================
    add_heading_bar(doc, "6. INVESTMENT RISKS & DISCONFIRMING EVIDENCE")
    add_body(
        doc,
        "Maintaining analytical objectivity requires weighing the concrete execution, credit, and regulatory hazards that could derail Citigroup's RoTCE trajectory or compress its P/TBV multiple toward our $87.09 Bear Case (-25.6%). Twelve key risks across four categories merit ongoing monitoring:"
    )
    risk_rows = [
        ["Regulatory", "Open 2020 OCC & FRB Consent Orders", "Despite the Dec 2025 termination of the OCC's July 2024 amendment, both original 2020 orders remain open as of 3Q26. Any remediation setback could prolong compliance spend or cap multiple expansion."],
        ["Regulatory", "CCAR SCB & Basel III Endgame RWA", "While the 3.6% SCB is locked through Dec 31, 2027, adverse post-2027 stress tests or operational/market RWA inflation could lift minimum CET1 above 11.6% and slow the $30B buyback pace."],
        ["Regulatory", "Legacy IT & Operational Risk", "Global multi-country legacy systems remain vulnerable to operational or manual processing errors; maintaining automated controls is critical to regulatory credibility."],
        ["Credit", "U.S. Consumer Card Credit Cycle (USCC)", "$181B avg card loans plus the $7.2B AA portfolio expose Citi to U.S. unemployment spikes; NCLs rising from ~3.9% to 5.5%+ would add $3B–$5B in annual credit provisions (Bear Case: 165 bps)."],
        ["Credit", "Card APR / Late-Fee & Routing Regulation", "Potential federal APR caps, CFPB late-fee limits, or Credit Card Competition Act routing mandates could pressure USCC yields and $7.9B (9M26) interchange fees."],
        ["Credit", "Corporate & Leveraged Lending Stress", "Corporate loans expanded +20% YoY to $401B; a sharp global default cycle could elevate wholesale losses despite strong IG mix and Banking credit hedges."],
        ["Macro / FX", "Aggressive Global Rate Cuts (NII Risk)", "NII represents 68%–70% of revenue; rapid Fed/ECB rate cuts toward <2.5% could compress deposit spreads across Services ($1.04T deposits) and Wealth ($419B deposits)."],
        ["Macro / FX", "Emerging Markets & Geopolitical Shocks", "Presence in 180+ jurisdictions exposes Citi to tariffs, sanctions, sovereign defaults, and EM currency volatility (e.g., Argentina), though Russia exit closed Feb 2026."],
        ["Macro / FX", "Markets & Investment Banking Cyclicality", "Markets (27% of rev) and Banking (8%) depend on capital markets activity; a prolonged trading/M&A freeze would compress consolidated RoTCE by 150–250 bps."],
        ["Strategic", "Banamex IPO Execution & Mexico Credit", "Citi holds 51% voting stock in Banamex ($32B loans; Mexico Consumer NCLs rose to 6.68% in 3Q26). Delayed or discounted IPO execution prolongs All Other TCE drag."],
        ["Strategic", "American Airlines Portfolio Integration", "Upfront rewards/partner accruals pushed USCC NIR to $(758)M in 3Q26; sustained spend retention is required to earn targeted card returns."],
        ["Strategic", "DTA Utilization & Global Pillar Two Tax", "Realizing ~$10.7B–$13.9B of disallowed DTAs requires durable U.S. taxable profits; adverse tax legislation could push effective tax rates above our 24.0% Base Case."],
    ]
    add_styled_table(doc, ["Category", "Risk Factor", "Analytical Assessment & Bear-Case Sensitivity"],
                     risk_rows, [0.95, 1.95, 4.40], font_size=7.8,
                     footnote="Source: Citigroup FY2025 Form 10-K Item 1A Risk Factors, Q3 2026 Form 10-Q, and Analyst Assessment.")

    # =========================================================================
    # APPENDIX A & B: PRIMARY DATA SOURCES & IMPORTANT DISCLOSURES
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A: PRIMARY DATA SOURCES & REFERENCES")
    sources = [
        "1. Citigroup Inc. FY2025 Form 10-K (period ended December 31, 2025; filed with SEC February 20, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000083100126000011/c-20251231.htm",
        "2. Citigroup Inc. Q3 2026 Form 10-Q (period ended September 30, 2026; filed with SEC November 5, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000083100126000111/c-20260930.htm",
        "3. Citigroup Inc. Q3 2026 Earnings Release & Quarterly Financial Data Supplement (Form 8-K Exhibits 99.1 & 99.2, October 13, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000110465926115323/c-20261013x8k.htm",
        "4. Citigroup Inc. Recast Five-Year Historical Quarterly Financial Data Supplement (2021–2025) (Form 8-K Ex. 99.1, April 3, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000110465926039663/c-20260403x8k.htm",
        "5. Citigroup Inc. 2026 Definitive Proxy Statement (DEF 14A, filed April 2, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000120677426000438/citi4583461-def14a.htm",
        "6. Citigroup Inc. Q2 2026 Earnings Release ($30B Buyback Plan & +12% Dividend Increase, Form 8-K Ex. 99.1, July 14, 2026) — https://www.sec.gov/Archives/edgar/data/831001/000110465926083383/c-20260714x8k.htm",
        "7. Citigroup Inc. 2026 Investor Day Presentations & FAQs (May 7, 2026) and OCC Consent Order Amendment Termination (OCC AA-ENF-2025-64, December 11, 2025).",
        "8. Market & Peer Data: Yahoo Finance NYSE closing prices and U.S. 10-Year Treasury (^TNX = 4.923%) as of November 30, 2026; SEC EDGAR Q3 2026 XBRL filings for JPM, BAC, WFC, GS, MS, USB, PNC, COF, STT, and NTRS.",
    ]
    for src in sources:
        add_body(doc, src, space_after=2.5)

    add_heading_bar(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_body(
        doc,
        "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This document is a preliminary research draft prepared solely for internal review and discussion by qualified investment professionals. It has NOT been approved for external publication, client distribution, or trade execution. Analyst sign-off ([ANALYST NAME — REVIEW REQUIRED]) is required prior to any institutional release.",
        space_after=3.5
    )
    add_body(
        doc,
        "NOT INVESTMENT ADVICE: Nothing in this report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security or financial instrument. All forward-looking estimates, operating projections, valuation weights, scenario probabilities, and target prices are explicitly analyst assumptions ([ASSUMPTION]) subject to material macroeconomic, regulatory, credit, and execution uncertainties. Historical figures are sourced directly from SEC EDGAR filings and verified market feeds as of November 30, 2026.",
        space_after=3.5
    )
    add_body(
        doc,
        "RATING SCALE DEFINITION: Standardized 12-Month Price Return Scale — BUY: >= +15.0% implied 12-month price appreciation; HOLD: -10.0% to +15.0%; SELL: <= -10.0%. Citigroup Inc. (NYSE: C) implies +22.1% 12-month price appreciation ($143.00 target vs. $117.12 spot) and +24.6% total return including forward dividends, corresponding to a BUY rating.",
        space_after=2.0
    )

    doc.save(OUT_DOCX)
    print(f"Saved Institutional Initiation Report DOCX -> {OUT_DOCX}")


if __name__ == "__main__":
    main()
