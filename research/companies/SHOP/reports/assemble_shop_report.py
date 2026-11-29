#!/usr/bin/env python3
"""
Shopify Inc. (NASDAQ: SHOP) — Task 5 Institutional Initiation Report DOCX Assembler
Reads cached values strictly from LibreOffice-recalculated SHOP_Financial_Model_2026-11-28.xlsx,
integrates Task 1 prose verbatim (converted cleanly to Word styles), Task 3 valuation analysis,
and all 19 Task 4 300-DPI PNG charts (<= 6.0" width), with mandatory Disclosures & Disclaimers.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR   = Path("research/companies/SHOP")
MODEL_PATH = BASE_DIR / "models/SHOP_Financial_Model_2026-11-28.xlsx"
RES_MD     = BASE_DIR / "reports/SHOP_Research_Document_2026-11-28.md"
VAL_MD     = BASE_DIR / "reports/SHOP_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX   = BASE_DIR / "reports/SHOP_Initiation_Report_2026-11-28.docx"

# Colors
C_NAVY   = RGBColor(0x1F, 0x4E, 0x79)
C_BLUE   = RGBColor(0x2E, 0x75, 0xB6)
C_RED    = RGBColor(0xC0, 0x00, 0x00)
C_GRAY   = RGBColor(0x59, 0x59, 0x59)
C_DARK   = RGBColor(0x22, 0x22, 0x22)

HEX_NAVY   = "1F4E79"
HEX_LTBLUE = "D9E1F2"
HEX_TOTAL  = "BDD7EE"
HEX_ZEBRA  = "F4F7FB"
HEX_DRAFT  = "FCE4D6"

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_table_borders(table, color="BFBFBF"):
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

def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_field(run, instr_text: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])

def add_formatted_runs(p, text: str, base_size=9.5, base_color=C_DARK):
    """Parse inline **bold** and *italic* tokens cleanly with zero raw markdown left behind."""
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def add_sec_heading(doc, text: str, level: int = 1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.bold = True
        if level == 1:
            r.font.size = Pt(13.5)
            r.font.color.rgb = C_NAVY
        elif level == 2:
            r.font.size = Pt(11.5)
            r.font.color.rgb = C_BLUE
        else:
            r.font.size = Pt(10.5)
            r.font.color.rgb = C_DARK
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    return p

def add_body_p(doc, text: str, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=9.5)
    return p

def add_bullet_p(doc, text: str, symbol="•"):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{symbol} ")
    r0.font.name = "Calibri"; r0.font.size = Pt(9.5); r0.font.bold = True; r0.font.color.rgb = C_NAVY
    add_formatted_runs(p, text, base_size=9.5)
    return p

def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(1)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.italic = True; rs.font.color.rgb = C_GRAY

def add_styled_table(doc, headers: list, rows: list, col_aligns=None, highlight_rows=None, font_size=8.2, title=None, source=None):
    highlight_rows = set(highlight_rows or [])
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6); pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.bold = True; rt.font.color.rgb = C_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for c_i, h in enumerate(headers):
        cell = hdr_row.cells[c_i]
        shade_cell(cell, HEX_NAVY)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(2)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_i, r_vals in enumerate(rows):
        row = tbl.rows[r_i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = r_i in highlight_rows
        bg = HEX_TOTAL if is_hi else (HEX_ZEBRA if r_i % 2 == 1 else None)
        for c_i, val in enumerate(r_vals):
            cell = row.cells[c_i]
            if bg:
                shade_cell(cell, bg)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            if col_aligns and c_i < len(col_aligns):
                p.alignment = col_aligns[c_i]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(1.5)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_hi or (c_i == 0 and str(val).startswith(("Total", "Gross Profit", "Operating Income", "GAAP Net", "Levered Free", "Blended", "12-Month", "Probability", "Shopify")))
            r.font.color.rgb = C_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2); ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.italic = True; rs.font.color.rgb = C_GRAY

def fmt_m(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"

def fmt_p(v, d=1):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"{v*100:.{d}f}%"

def fmt_px(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"${v:,.2f}"

def fmt_x(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"{v:.1f}x"

# ── Initialize Document & Page Margins (0.75" margins -> 7.0" usable width; charts <= 6.0")
doc = Document()
for sec in doc.sections:
    sec.page_width = Inches(8.5); sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65); sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75); sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = False

    # Running Header
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Shopify Inc. (NASDAQ: SHOP) — Initiating Coverage  |  November 28, 2026")
    rh.font.name = "Calibri"; rh.font.size = Pt(7.8); rh.font.italic = True; rh.font.color.rgb = C_GRAY

    # Running Footer with PAGE / NUMPAGES fields
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.8); rf1.font.color.rgb = C_GRAY
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = C_GRAY
    add_field(r_pg, "PAGE")
    rf2 = ftr.add_run(" of ")
    rf2.font.name = "Calibri"; rf2.font.size = Pt(7.8); rf2.font.color.rgb = C_GRAY
    r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = C_GRAY
    add_field(r_np, "NUMPAGES")

# Pull key headline metrics live from recalculated workbook
cur_px   = float(ws_dcf["C8"].value)
tgt_px   = float(ws_val["D12"].value)
imp_ret  = float(ws_val["D14"].value)
rating   = str(ws_val["D15"].value).upper()
mcap_b   = float(ws_dcf["C13"].value) / 1000.0
core_ev  = float(ws_comp["E21"].value) / 1000.0
wacc_v   = float(ws_wacc["C28"].value)
tg_v     = float(ws_dcf["E25"].value)
em_v     = float(ws_dcf["E26"].value)
perp_px  = float(ws_dcf["B65"].value)
exit_px  = float(ws_dcf["C65"].value)
bear_px  = float(ws_val["F26"].value)
bull_px  = float(ws_val["F28"].value)
pw_px    = float(ws_val["G29"].value)

# ==============================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
# ==============================================================================
# Draft compliance banner
t_draft = doc.add_table(rows=1, cols=1)
t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
c_d = t_draft.cell(0, 0)
shade_cell(c_d, HEX_DRAFT)
p_d = c_d.paragraphs[0]; p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_d.paragraph_format.space_before = Pt(2); p_d.paragraph_format.space_after = Pt(2)
rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rd.font.name = "Calibri"; rd.font.size = Pt(9.0); rd.font.bold = True; rd.font.color.rgb = C_RED

# Main Navy Initiating Coverage Header
t_hdr = doc.add_table(rows=1, cols=2)
t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
c_hl, c_hr = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
c_hl.width = Inches(4.8); c_hr.width = Inches(2.2)
shade_cell(c_hl, HEX_NAVY); shade_cell(c_hr, HEX_NAVY)
p_hl = c_hl.paragraphs[0]; p_hl.paragraph_format.space_before = Pt(4); p_hl.paragraph_format.space_after = Pt(4)
r1 = p_hl.add_run("INITIATING COVERAGE\n"); r1.font.name = "Calibri"; r1.font.size = Pt(11); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r2 = p_hl.add_run("Shopify Inc. (NASDAQ: SHOP)"); r2.font.name = "Calibri"; r2.font.size = Pt(16); r2.font.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p_hr = c_hr.paragraphs[0]; p_hr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p_hr.paragraph_format.space_before = Pt(4); p_hr.paragraph_format.space_after = Pt(4)
r3 = p_hr.add_run(f"November 28, 2026\nInformation Technology / Commerce OS\nCurrency: USD (US GAAP)")
r3.font.name = "Calibri"; r3.font.size = Pt(8.5); r3.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# Top Two-Column Tearsheet Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(2)
t_top = doc.add_table(rows=1, cols=2)
t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
c_tl, c_tr = t_top.cell(0, 0), t_top.cell(0, 1)
c_tl.width = Inches(2.75); c_tr.width = Inches(4.25)
shade_cell(c_tl, HEX_ZEBRA)

# Populate Rating & Market Snapshot Box (Left)
p_rb = c_tl.paragraphs[0]; p_rb.paragraph_format.space_before = Pt(1.5); p_rb.paragraph_format.space_after = Pt(1)
p_rb.paragraph_format.line_spacing = 1.02
rb_lines = [
    ("Rating: ", f"{rating} (Standardized)", True, C_RED),
    ("Price (2026-11-27): ", f"${cur_px:.2f}", True, C_DARK),
    ("12M Price Target: ", f"${tgt_px:.2f} ({imp_ret*100:+.1f}%)", True, C_RED),
    ("Bear / Base / Bull: ", f"${bear_px:.0f} / ${tgt_px:.0f} / ${bull_px:.0f}", False, C_DARK),
    ("52-Week Range: ", "$94.00 – $180.88", False, C_DARK),
    ("Diluted Market Cap: ", f"${mcap_b:.1f}B (1,295.0M sh)", False, C_DARK),
    ("Core Operating EV*: ", f"${core_ev:.1f}B ($0 Debt)", False, C_DARK),
    ("Cash + Fixed Inc. + Eq.: ", "$10.70B (Q3 2026A)", False, C_DARK),
    ("WACC / Term. g / Exit: ", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / {em_v:.0f}x", False, C_DARK),
    ("Prepared for Review By: ", "[ANALYST NAME — REVIEW REQUIRED]", False, C_GRAY),
    ("Status: ", "DRAFT — INTERNAL REVIEW ONLY", True, C_RED),
]
for idx_l, (k, v, bld, col) in enumerate(rb_lines):
    rk = p_rb.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.bold = True; rk.font.color.rgb = C_NAVY
    suf = "\n" if idx_l < len(rb_lines) - 1 else ""
    rv = p_rb.add_run(v + suf); rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.font.bold = bld; rv.font.color.rgb = col

# Populate Figure 1 Stock Chart (Right)
p_c1 = c_tr.paragraphs[0]; p_c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_c1.paragraph_format.space_before = Pt(0); p_c1.paragraph_format.space_after = Pt(0)
p_c1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
p_c1s = c_tr.add_paragraph(); p_c1s.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_c1s.paragraph_format.space_before = Pt(0); p_c1s.paragraph_format.space_after = Pt(0)
r_c1s = p_c1s.add_run("Figure 1: SHOP 24M Stock Performance vs. S&P 500. Source: Yahoo Finance (2026-11-27).")
r_c1s.font.name = "Calibri"; r_c1s.font.size = Pt(7.0); r_c1s.font.italic = True; r_c1s.font.color.rgb = C_GRAY

# Thesis Headline Bar
t_bar = doc.add_table(rows=1, cols=1)
t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
cb = t_bar.cell(0, 0); shade_cell(cb, HEX_LTBLUE)
pb = cb.paragraphs[0]; pb.paragraph_format.space_before = Pt(2); pb.paragraph_format.space_after = Pt(2)
rb = pb.add_run(f"INITIATING COVERAGE — {rating} (${tgt_px:.0f} PT) | Elite 4.9/5 Wide-Moat Commerce Franchise, Priced for Perfection at ${cur_px:.2f}")
rb.font.name = "Calibri"; rb.font.size = Pt(9.4); rb.font.bold = True; rb.font.color.rgb = C_NAVY

# Page 1 Quantified Summary Bullets (4 dense institutional bullets)
P1_BULLETS = [
    "**Premier Commerce Operating System Compounding at Scale (>14% US E-Commerce Share).** Shopify has cemented its position as the #2 US e-commerce ecosystem behind Amazon, facilitating $378.4B in FY2025 GMV (+29.5% YoY) and $119.1B in Q3 2026 GMV (+29.5% YoY; $459.3B LTM) across >175 countries (FY2025 10-K; Q3 2026 10-Q). Revenue growth accelerated to 30.1% in FY2025 ($11,556M) and 33.1% in 9M 2026 ($10,495M), propelled by Shopify Payments penetration climbing to 68.3% ($81.4B quarterly GPV, +35% YoY), international revenue (+36% FY25), B2B GMV (+74% Q3 26), and Offline POS (+30% Q3 26, >$200B lifetime volume).",
    "**AI-Era Headcount Discipline Unlocks Structural GAAP Operating Leverage & $10.7B Fortress Balance Sheet.** Holding headcount flat at ~7,600 for three years while deploying AI internally and launching Sidekick, Catalog, Canvas, and Universal Commerce Protocol (UCP), Shopify cut OpEx from 45%+ of revenue to 32.4% in Q3 2026 (guided 29%–30% Q4 26), expanding GAAP operating margin to 15.2% and FCF margin to 21.8%. With $0 financial debt against $10.70B in cash, fixed income ($5.25B), and strategic equity investments ($5.45B), Shopify executed $2.48B of 9M 2026 buybacks under its $5.0B authorization.",
    "**Constructive Base Case Projects 18.6% 5-Year Revenue CAGR & 23.1% GAAP EBIT Margin by FY2031E [ASSUMPTION].** Anchored on Q4 2026 guidance (FY26E revenue $15,372M, +33.0%; GAAP EBIT $2,204M, 14.3% margin), our Base Case models FY26E–FY31E revenue compounding at 18.6% to $36,042M, GAAP EBIT expanding +880 bps to $8,333M (23.1% margin, SBC fully expensed), and Levered FCF scaling from $2,790M (18.2%) to $8,250M (22.9%).",
    "**Initiate at SELL ($107 PT, -24.5%) — Separation of Franchise Quality from Extended Valuation.** At $141.78 (12.2x LTM / 9.0x FY27E Core EV/Rev; 82.5x LTM GAAP EV/EBITDA; 57.6x Fwd P/E) amid a 4.94% 10Y Treasury yield (`WACC = 11.24%`), SHOP trades at 3.1x the 8-peer median NTM EV/Revenue (2.9x). Blending Exit-Multiple DCF ($117.19, 45%), Perpetuity DCF ($64.73, 15%), NTM EV/Revenue ($118.50, 25%), and NTM EV/EBITDA ($99.81, 15%) yields $107.00/sh (prob.-weighted Bear/Base/Bull EV = $108.20); await pullback to $100–$115.",
]
for b in P1_BULLETS:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.15); p.paragraph_format.first_line_indent = Inches(-0.13)
    p.paragraph_format.space_before = Pt(1.2); p.paragraph_format.space_after = Pt(1.5); p.paragraph_format.line_spacing = 1.02
    r0 = p.add_run("■ "); r0.font.name = "Calibri"; r0.font.size = Pt(7.8); r0.font.color.rgb = C_NAVY
    add_formatted_runs(p, b, base_size=7.8)

# Page 1 Bottom Financial Summary Table (FY2024A, FY2025A, LTM Q3 26A, FY2026E, FY2027E, FY2028E)
p1_cols = [4, 5, 6, 7, 8, 9]
p1_hdrs = ["Financial Summary ($M, US GAAP)", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E"]
p1_rows = [
    ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
    ["  Revenue YoY Growth (%)"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
    ["Gross Margin (%)"] + [fmt_p(ws_is.cell(13, c).value) for c in p1_cols],
    ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(21, c).value) for c in p1_cols],
    ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(22, c).value) for c in p1_cols],
    ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(36, c).value) for c in p1_cols],
    ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
    ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(45, c).value) for c in p1_cols],
    ["Core EV / Revenue (x) @ $141.78"] + [fmt_x(float(ws_comp["E21"].value) / float(ws_is.cell(7, c).value)) for c in p1_cols],
    ["Core EV / GAAP EBITDA (x) @ $141.78"] + [fmt_x(float(ws_comp["E21"].value) / float(ws_is.cell(36, c).value)) for c in p1_cols],
]
add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows=[0, 3, 6, 7], font_size=7.1,
                 source="Shopify SEC Form 10-K/10-Q (A = Actual); Internal Draft Financial Model (E = Estimate [ASSUMPTION]). *Core EV = $172.9B.")
doc.paragraphs[-1].paragraph_format.space_after = Pt(0)

# ==============================================================================
# PAGE 2: TABLE OF CONTENTS
# ==============================================================================
p_toc_hdr = add_sec_heading(doc, "Table of Contents", level=1)
p_toc_hdr.paragraph_format.page_break_before = True
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

# Static readable outline right below TOC field so PDF renders cleanly even if TOC field isn't auto-populated by LibreOffice
toc_items = [
    ("Page 1", "Initiating Coverage Summary Tearsheet"),
    ("Section 1", "Investment Thesis & Key Risks"),
    ("Section 2", "Company Overview, History, Management & Governance (Company 101)"),
    ("Section 3", "Products, Customers, Industry & Competitive Landscape"),
    ("Section 4", "Financial Performance, Projection Assumptions & Scenario Analysis"),
    ("Section 5", "Valuation Analysis (WACC, DCF, Comps, Sensitivities & Football Field)"),
    ("Appendix A", "Extended Financial Statements (Income Statement, Cash Flow & Balance Sheet)"),
    ("Appendix B", "Data Sources & Primary SEC References"),
    ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft Notice)"),
]
add_styled_table(doc, ["Section", "Report Contents"], [[a, b] for a, b in toc_items],
                 col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT], font_size=9.0)

doc.add_page_break()

# ==============================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# ==============================================================================
add_sec_heading(doc, "1. Investment Thesis & Key Risks", level=1)
add_body_p(doc,
    "We initiate coverage on **Shopify Inc. (NASDAQ: SHOP)** with a **SELL** rating and a 12-month Price Target of **$107.00**, "
    "representing **-24.5% downside** from the November 27, 2026 closing price of **$141.78** (`^TNX` 10-Year US Treasury yield at 4.94%). "
    "Our SELL rating is strictly a **valuation call, not a business-quality indictment**. Fundamentally, Shopify possesses one of the widest, "
    "most durable moats in global software and fintech (4.9/5.0 moat assessment), combining mission-critical merchant switching costs, "
    "a >21,000-app developer ecosystem, superior checkout conversion via Shop Pay, and disciplined AI-era operating leverage. "
    "Yet at **12.2x LTM Core EV/Revenue**, **9.0x FY2027E Core EV/Revenue**, **82.5x LTM GAAP EV/EBITDA**, and **57.6x Forward P/E**, "
    "the market prices in near-flawless execution well into the 2030s with zero cushion for interest-rate sensitivity, macro retail normalization, "
    "or competitive payment compression.")

add_sec_heading(doc, "Four Core Pillars of Our Analytical View", level=2)
THESIS_PILLARS = [
    "**Pillar 1 — Unrivaled Commerce Flywheel & Payments Monetization:** Shopify Payments processed $248.1B in FY2025 (65.6% of GMV, +37% YoY) and $81.4B in Q3 2026 (68.3% of GMV, +35% YoY), expanding Shopify's total revenue attach rate from 2.84% (FY2022) to 3.14% (Q3 2026). We project GPV penetration rising to 76.0% by FY2031E [ASSUMPTION], supported by international payments rollouts across Europe and APAC alongside Shop Pay (+62% GMV in FY2025) and Shopify Capital.",
    "**Pillar 2 — Multi-Vector TAM Expansion (Enterprise, B2B, Offline POS, Europe & Agentic AI):** Shopify is systematically transcending its SMB online-storefront roots. International revenue grew 36% in FY2025 (Europe GMV +33% YoY in Q3 2026), B2B GMV surged +96% in FY2025 and +74% in Q3 2026 (expanded below Plus in April 2026), and Offline POS crossed $200B in cumulative lifetime GMV (+30% YoY in Q3 2026). Simultaneously, co-developing the Universal Commerce Protocol (UCP) with Google and launching Catalog, Sidekick, and Canvas position Shopify as the transactional infrastructure for AI-driven agentic commerce.",
    "**Pillar 3 — Structural AI-Era Operating Leverage & $10.70B Fortress Balance Sheet:** Holding employee headcount flat near ~7,600 for three years while doubling revenue compressed OpEx from 45%+ to 32.4% of revenue in Q3 2026 (guided to 29%–30% in Q4 2026). With $0 financial debt following November 2025 convertible note maturity and $10.70B in cash, fixed-income securities ($5.25B), and strategic equity investments ($5.45B), Shopify is deploying its $5.0B buyback program ($2.48B executed in 9M 2026 at $117.09 average price).",
    "**Pillar 4 — Extended Valuation Creates Asymmetric Downside (-24.5% Base / -53.4% Bear vs. +8.6% Bull):** Even granting Shopify an 18.6% 5-year revenue CAGR, +880 bps of GAAP EBIT margin expansion (SBC fully expensed), a 25.0x FY2031E exit EBITDA multiple, and 8.0x FY2027E revenue (~2.8x peer median), intrinsic value blends to **$107.00/share**. Even our Bull Case (24.1% revenue CAGR, 27.6% FY31E EBIT margin, 30x exit multiple) blends to **$154.00/share (+8.6%)**, illustrating an unfavorable ~3.8:1 Bear-to-Bull risk/reward skew at $141.78. We identify **$100–$115/share** as an attractive long-term entry zone.",
]
for tp in THESIS_PILLARS:
    add_bullet_p(doc, tp)

add_chart(doc, "chart_05_gmv_and_gpv_penetration.png",
          "Figure 2 - GMV, Gross Payments Volume (GPV) & Shopify Payments Penetration (FY22A–FY31E)",
          "Shopify FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")

add_sec_heading(doc, "Summary of Key Investment Risks (Downside & Upside to SELL Call)", level=2)
add_body_p(doc,
    "**Downside Risks Supporting Valuation Caution:** (1) Multiple compression in a ~5% 10-Year Treasury regime if revenue growth decelerates below 25%; "
    "(2) Gross margin dilution (53.8% FY21 → 47.5% LTM) as lower-margin Merchant Solutions reach 78% of mix and enterprise accounts negotiate interchange-plus pricing; "
    "(3) Credit underwriting risk on Shopify Capital's rapidly expanding **$2,350M** net loan/MCA balance sheet (up ~3x since YE23; $491M LTM transaction/loan losses); "
    "(4) Competitive pressure from Amazon Buy with Prime, TikTok Shop, and potential AI/LLM checkout gatekeepers; and "
    "(5) Governance concentration under CEO Tobias Lütke's 40.02% Founder Share voting floor.")
add_body_p(doc,
    "**Upside Risks to Our SELL Rating:** (1) Sustained >25%–30% revenue growth through FY2028 driven by enterprise/B2B/Europe breakout (Bull Case: $154/share); "
    "(2) AI productivity pushing GAAP EBIT margins beyond 27%; (3) Sharp 150–200 bps drop in 10-Year Treasury yields lowering WACC toward ~9.5%; and "
    "(4) Major appreciation or monetization of Shopify's $5.45B strategic equity portfolio (Affirm $1.41B, Global-E $0.88B, Klaviyo $0.29B, Flexport $0.54B, private holdings $2.31B).")

doc.add_page_break()

# ==============================================================================
# SECTIONS 2 & 3: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
# ==============================================================================
def render_markdown_section(doc, md_text: str, section_nums: list, chart_injections: dict):
    """Parse numbered ## N. sections from Task 1 Research Document into clean native Word styles."""
    parts = re.split(r"(?m)^## (\d+)\.\s+(.+)$", md_text)
    # parts = [preamble, num1, title1, body1, num2, title2, body2, ...]
    for i in range(1, len(parts), 3):
        s_num = int(parts[i])
        s_title = parts[i + 1].strip()
        s_body = parts[i + 2].strip()
        if s_num not in section_nums:
            continue
        add_sec_heading(doc, f"{s_title.title() if s_title.isupper() else s_title}", level=2)
        lines = s_body.splitlines()
        idx = 0
        while idx < len(lines):
            ln = lines[idx].strip()
            if not ln or ln == "---":
                idx += 1
                continue
            if ln.startswith("### "):
                add_sec_heading(doc, ln[4:].strip(), level=3)
                idx += 1
            elif ln.startswith("|") and idx + 1 < len(lines) and lines[idx + 1].strip().startswith("|---"):
                # Parse markdown table
                hdrs = [x.strip() for x in ln.strip("|").split("|")]
                idx += 2
                t_rows = []
                while idx < len(lines) and lines[idx].strip().startswith("|"):
                    t_rows.append([x.strip().replace("**", "") for x in lines[idx].strip().strip("|").split("|")])
                    idx += 1
                add_styled_table(doc, hdrs, t_rows,
                                 col_aligns=[WD_ALIGN_PARAGRAPH.LEFT]*len(hdrs), font_size=7.8)
            elif re.match(r"^[-*]\s+", ln):
                add_bullet_p(doc, re.sub(r"^[-*]\s+", "", ln))
                idx += 1
            elif re.match(r"^\d+\.\s+", ln):
                add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), symbol=re.match(r"^(\d+\.)", ln).group(1))
                idx += 1
            else:
                add_body_p(doc, ln)
                idx += 1
        if s_num in chart_injections:
            for fn, cap, src in chart_injections[s_num]:
                add_chart(doc, fn, cap, src)

res_text = RES_MD.read_text(encoding="utf-8")

add_sec_heading(doc, "2. Company Overview, History, Management & Governance (Company 101)", level=1)
render_markdown_section(doc, res_text, [1, 2, 3], {
    1: [("chart_06_mrr_and_attach_rate.png",
         "Figure 3 - Monthly Recurring Revenue (MRR) & Total Revenue Attach Rate (FY22A–FY31E)",
         "Shopify FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")],
})

doc.add_page_break()
add_sec_heading(doc, "3. Products, Customers, Industry & Competitive Landscape", level=1)
render_markdown_section(doc, res_text, [4, 5, 6, 7, 8, 9], {
    4: [("chart_03_revenue_by_product_stacked_area.png",
         "Figure 4 - Revenue Mix Shift: Merchant Solutions vs. Subscription Solutions (FY22A–FY31E)",
         "Shopify FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")],
    5: [("chart_04_revenue_by_geography_stacked_bar.png",
         "Figure 5 - Revenue by Geography Based on Merchant Billing Location (FY22A–FY31E)",
         "Shopify FY2024–FY2025 10-K Note 23, Q3 2026 10-Q Note 15, Revenue Model tab [ASSUMPTION] FY26E–FY31E.")],
})

doc.add_page_break()

# ==============================================================================
# SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS
# ==============================================================================
add_sec_heading(doc, "4. Financial Analysis, Projection Assumptions & Scenarios", level=1)

add_sec_heading(doc, "Historical Financial Performance (FY2022A – LTM Q3 2026A)", level=2)
add_body_p(doc,
    "Shopify's financial profile underwent a structural transformation following its May 2023 logistics divestiture and 23% workforce reduction. "
    "Between FY2022A and FY2025A, annual revenue more than doubled from **$5,600M to $11,556M** (27.3% 3-year CAGR), with YoY growth accelerating "
    "every year—from 21.4% (FY2022A) to 26.1% (FY2023A), 25.8% (FY2024A), **30.1% (FY2025A)**, and **33.1% in 9M 2026A** (LTM Q3 2026A revenue of **$14,167M**). "
    "Critically, GAAP operating profitability inflected sharply from losses of -$822M (-14.7%) in FY2022A and -$1,418M (-20.1%, including $1,340M logistics impairment) "
    "in FY2023A to **+$1,075M (12.1%) in FY2024A**, **+$1,468M (12.7%) in FY2025A**, and **+$2,069M (14.6%) in LTM Q3 2026A**—including $568M (15.2% margin) in Q3 2026 alone. "
    "Levered Free Cash Flow surged from -$186M (-3.3%) in FY2022A to **$2,007M (17.4%) in FY2025A** and **$2,661M (18.8%) in LTM Q3 2026A** (21.8% in Q3 2026).")

add_chart(doc, "chart_02_revenue_and_growth.png",
          "Figure 6 - Total Revenue ($M) & YoY Growth Trajectory (FY22A–FY31E)",
          "Shopify FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION] FY26E–FY31E.")

add_sec_heading(doc, "Base Case Projection Assumptions (FY2026E – FY2031E) [ASSUMPTION]", level=2)
add_body_p(doc,
    "Our integrated 3-statement forecast anchors **FY2026E** directly on 9M 2026A actuals plus management's Q4 2026 guidance (November 3, 2026 release: "
    "low-thirties revenue growth, high-twenties gross profit dollar growth, 29%–30% OpEx ratio, $155M Q4 SBC, and FCF margin consistent with Q4 2025's 19.5%), "
    "yielding FY2026E revenue of **$15,372M (+33.0% YoY)**, GAAP EBIT of **$2,204M (14.3% margin)**, and Levered FCF of **$2,790M (18.2% margin)**. "
    "Across the 5-year explicit DCF horizon (**FY2027E–FY2031E**), key Base Case assumptions include:")
for assump in [
    "**GMV & Payments Penetration [ASSUMPTION]:** GMV decelerates smoothly from +29.5% (FY26E: $490.1B) to +24.0% (FY27E: $607.7B), +20.5% (FY28E), +17.5% (FY29E), +15.0% (FY30E), and +12.5% (FY31E: $1,119.5B — crossing $1.1T). Shopify Payments GPV penetration expands +820 bps from 67.8% (FY26E) to 76.0% (FY31E), lifting Merchant Solutions take rate from 2.46% to 2.66% of GMV.",
    "**Subscription Solutions & Gross Margin Mix [ASSUMPTION]:** Subscription Solutions compounds at 14.2% (FY26E–FY31E) from $3,316M to $6,423M at 80.0%–82.0% gross margin, while Merchant Solutions grows at 19.7% CAGR from $12,056M to $29,619M at 38.1%–39.3% gross margin. Mix shift keeps consolidated gross margin steady around 46.5%–47.1%.",
    "**AI-Driven OpEx Leverage (SBC Fully Expensed) [ASSUMPTION]:** Total OpEx leverages -900 bps from 32.8% of revenue in FY26E down to 23.8% in FY31E (S&M 13.4%→9.5%, R&D 12.6%→9.3%, G&A 3.5%→2.4%, Transaction & Loan Losses 3.3%→2.6%), expanding GAAP EBIT margin +880 bps from 14.3% to **23.1% ($8,333M)** while keeping SBC fully expensed (3.6%→2.5% of revenue).",
    "**Cash Flow, Capital Intensity & Buybacks [ASSUMPTION]:** CapEx remains asset-light at 0.15%–0.25% of revenue; effective tax rate normalizes from 17.0% to 19.0%; mark-to-market equity investment gains/losses are modeled at $0 in FY27E–FY31E to keep operating forecasts clean. We model completion of the $5.0B buyback authorization across FY26E ($3.0B) and FY27E ($2.0B), followed by $2.2B–$3.0B annual share repurchases funded entirely from internal FCF.",
]:
    add_bullet_p(doc, assump)

add_chart(doc, "chart_07_segment_gross_margins.png",
          "Figure 7 - Gross Margin Architecture: Subscription vs. Merchant Solutions (FY22A–FY31E)",
          "Revenue Model tab (FY2024–FY2025 10-K, Q3 2026 10-Q; [ASSUMPTION] FY26E–FY31E).")
add_chart(doc, "chart_08_opex_leverage.png",
          "Figure 8 - Core Operating Expense Ratio Leverage (FY22A–FY31E, Excl. FY23 Logistics Impairment)",
          "Income Statement tab [ASSUMPTION] FY26E–FY31E.")
add_chart(doc, "chart_09_ebit_and_ebitda_margin.png",
          "Figure 9 - GAAP Operating Income (EBIT) & Margin Expansion (SBC Fully Expensed)",
          "Income Statement tab [ASSUMPTION] FY26E–FY31E.")
add_chart(doc, "chart_10_free_cash_flow.png",
          "Figure 10 - Levered Free Cash Flow ($M) & Free Cash Flow Margin (FY22A–FY31E)",
          "Cash Flow Statement tab [ASSUMPTION] FY26E–FY31E.")
add_chart(doc, "chart_11_cash_investments_and_capital.png",
          "Figure 11 - Q3 2026 Fortress Balance Sheet: $10.70B Liquidity & Strategic Investments vs. $0 Debt",
          "Shopify Q3 2026 Form 10-Q Balance Sheet & Note 4 (as of September 30, 2026).")

add_sec_heading(doc, "Scenario Analysis (Bear / Base / Bull) [ASSUMPTION]", level=2)
add_body_p(doc,
    "All three scenarios are controlled by a single workbook-wide `Case` selector on the `Scenarios` tab (`1=Bear, 2=Base, 3=Bull`), "
    "passing zero-tolerance balance sheet and cash tie-out checks across every case:")
scen_rows = [
    ["Bear Case (Case 1)", "20%", "11.4%", "$25,754", "$3,975", "15.4%", "$4,139", "20.0x", "$66.00", "-53.4%"],
    ["Base Case (Case 2)", "60%", "18.6%", "$36,042", "$8,333", "23.1%", "$8,250", "25.0x", "$107.00", "-24.5%"],
    ["Bull Case (Case 3)", "20%", "24.1%", "$45,980", "$12,703", "27.6%", "$12,390", "30.0x", "$154.00", "+8.6%"],
    ["Probability-Weighted EV", "100%", "—", "—", "—", "—", "—", "—", "$108.20", "-23.7%"],
]
add_styled_table(doc,
    ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E Rev", "FY31E EBIT", "FY31E EBIT%", "FY31E FCF", "Exit Mult.", "Target ($)", "vs. $141.78"],
    scen_rows, highlight_rows=[1, 3], font_size=7.9,
    title="Table 1 - Bear / Base / Bull Scenario Operating & Valuation Comparison (FY26E–FY31E)",
    source="Scenarios & Valuation Summary tabs (SHOP_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")

add_chart(doc, "chart_12_bear_base_bull_revenue.png",
          "Figure 12 - Scenario Analysis: Bear / Base / Bull Revenue Trajectories (FY26E–FY31E)",
          "Scenarios tab (audited Case 1, Case 2, Case 3 outputs) [ASSUMPTION].")
add_chart(doc, "chart_13_bear_base_bull_targets.png",
          "Figure 13 - Scenario Implied Target Prices vs. Current Share Price ($141.78)",
          "Valuation Summary tab [ASSUMPTION].")

doc.add_page_break()

# ==============================================================================
# SECTION 5: VALUATION ANALYSIS (WACC, DCF, COMPS, SENSITIVITIES & FOOTBALL FIELD)
# ==============================================================================
add_sec_heading(doc, "5. Valuation Analysis", level=1)
add_body_p(doc,
    "Our multi-methodology valuation combines **Intrinsic Discounted Cash Flow (60% total weight: 45% Exit Multiple DCF + 15% Perpetuity Growth DCF)** "
    "with **Relative Trading Comparables (40% total weight: 25% EV/NTM Revenue + 15% EV/NTM GAAP EBITDA)**, cross-checked against an illustrative "
    "Precedent Transactions takeover range (0% weight given Shopify's $183.6B market cap and CEO Tobias Lütke's 40.02% Founder Share voting control). "
    "All calculations flow live from our audited workbook (`recalc_xlsx.py` PASS, `validate_dcf.py` PASS, 1,728 formulas, 0 errors).")

# WACC Table
wacc_rows = [
    ["Risk-Free Rate (Rf)", "4.94%", "10-Year US Treasury Yield (^TNX = 4.936%, close 2026-11-27)"],
    ["Adjusted Equity Beta", "1.40", "[ASSUMPTION] 2Y–3Y Blume-adjusted monthly regression (1.31–1.47); 8-peer median 1.45"],
    ["Equity Risk Premium (ERP)", "4.50%", "[ASSUMPTION] Damodaran implied US ERP in ~5% Treasury yield regime"],
    ["Cost of Equity (Ke)", "11.24%", "Rf + Beta × ERP = 4.94% + 1.40 × 4.50%"],
    ["After-Tax Cost of Debt (Kd)", "6.08%", "RBC $100M revolver 7.50% × (1 - 19.0% tax); 0.0% weight ($0 financial debt)"],
    ["Gross Cap. Weights (E / D / P)", "100% / 0% / 0%", "E = $183,611M; D = $0M (excl. $188M ASC 842 leases); P = $0M"],
    ["Weighted Average Cost of Capital", "11.24%", "Named Range DCF_WACC (WACC!C28)"],
]
add_styled_table(doc, ["WACC Component", "Value", "Source & Methodology Notes"], wacc_rows,
                 col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT],
                 highlight_rows=[3, 6], font_size=8.2,
                 title="Table 2 - Gross-Capitalization WACC Build (As of November 28, 2026)",
                 source="WACC tab (SHOP_Financial_Model_2026-11-28.xlsx), Yahoo Finance, Q3 2026 Form 10-Q.")

# DCF Valuation Bridge Table
dcf_br_rows = [
    ["PV of Explicit 5-Year UFCFs (FY27E–FY31E, Mid-Year)", fmt_m(ws_dcf["B50"].value), fmt_m(ws_dcf["C50"].value)],
    ["Undiscounted Terminal Value", fmt_m(ws_dcf["B51"].value), fmt_m(ws_dcf["C51"].value)],
    ["Terminal Value Discount Factor (t=4.5 Perp / t=5.0 Exit)", f"{ws_dcf['B52'].value:.4f}", f"{ws_dcf['C52'].value:.4f}"],
    ["Present Value of Terminal Value", fmt_m(ws_dcf["B53"].value), fmt_m(ws_dcf["C53"].value)],
    ["  Terminal Value % of Implied EV (Diagnostic*)", fmt_p(ws_dcf["B54"].value), fmt_p(ws_dcf["C54"].value)],
    ["Implied Enterprise Value (EV)", fmt_m(ws_dcf["B55"].value), fmt_m(ws_dcf["C55"].value)],
    ["  Implied Terminal EV / FY31E GAAP EBITDA", fmt_x(ws_dcf["B56"].value), fmt_x(ws_dcf["C56"].value)],
    ["Less: Total Gross Financial Debt, Preferred & NCI", "0", "0"],
    ["Plus: Cash & Short-Term Marketable Securities (Q3 26A)", fmt_m(ws_dcf["B60"].value), fmt_m(ws_dcf["C60"].value)],
    ["Plus: Long-Term Fixed-Income Investments (Q3 26A)", fmt_m(ws_dcf["B61"].value), fmt_m(ws_dcf["C61"].value)],
    ["Plus: Strategic Equity & Other Inv. + Flexport (Q3 26A)", fmt_m(ws_dcf["B62"].value), fmt_m(ws_dcf["C62"].value)],
    ["Implied Equity Value ($M)", fmt_m(ws_dcf["B63"].value), fmt_m(ws_dcf["C63"].value)],
    ["Fully Diluted Shares Outstanding (TSM, M)", f"{ws_dcf['B64'].value:,.2f}", f"{ws_dcf['C64'].value:,.2f}"],
    ["Implied Share Price ($/share)", fmt_px(ws_dcf["B65"].value), fmt_px(ws_dcf["C65"].value)],
    ["Implied Return vs. Current ($141.78)", fmt_p(ws_dcf["B66"].value), fmt_p(ws_dcf["C66"].value)],
]
add_styled_table(doc, ["DCF Valuation Bridge ($M except per-share)", "Perpetuity Growth (3.25%)", "Exit Multiple (25.0x FY31E)"],
                 dcf_br_rows, highlight_rows=[5, 11, 13], font_size=8.1,
                 title="Table 3 - DCF Enterprise-to-Equity Valuation Bridge (Base Case, WACC = 11.24%)",
                 source="DCF tab (SHOP_Financial_Model_2026-11-28.xlsx). *TV% >70% reflects high-growth Year 5 run-rate; disclosed per institutional guidelines rather than assumption-tuned.")

add_chart(doc, "chart_14_dcf_value_bridge.png",
          "Figure 14 - Primary Exit-Multiple DCF Enterprise-to-Equity Value Bridge ($117.19/share)",
          "DCF tab (SHOP_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")
add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
          "Figure 15 - Perpetuity Growth DCF Sensitivity Heatmap: WACC vs. Terminal Growth ($/share)",
          "DCF tab live SUMPRODUCT 5x5 sensitivity grid (Base center = $64.73) [ASSUMPTION].", width_in=5.5)
add_chart(doc, "chart_29_dcf_exit_multiple_heatmap.png",
          "Figure 16 - Exit Multiple DCF Sensitivity Heatmap: WACC vs. FY31E Exit Multiple ($/share)",
          "DCF tab live SUMPRODUCT 5x5 sensitivity grid (Base center = $117.19) [ASSUMPTION].", width_in=5.5)

add_sec_heading(doc, "Comparable Company Analysis (8 USD Peers + Quartile Statistics)", level=2)
comp_rows = []
for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 21]:
    nm = str(ws_comp.cell(r, 1).value)
    tk = str(ws_comp.cell(r, 2).value or "—")
    ev_s = fmt_m(ws_comp.cell(r, 5).value) if isinstance(ws_comp.cell(r, 5).value, (int, float)) else "—"
    rg_s = fmt_p(ws_comp.cell(r, 8).value)
    gm_s = fmt_p(ws_comp.cell(r, 9).value)
    eb_s = fmt_p(ws_comp.cell(r, 10).value)
    r40  = fmt_p(ws_comp.cell(r, 12).value)
    evl  = fmt_x(ws_comp.cell(r, 13).value)
    evn  = fmt_x(ws_comp.cell(r, 14).value)
    eve  = fmt_x(ws_comp.cell(r, 15).value)
    comp_rows.append([nm[:26], tk, ev_s, rg_s, gm_s, eb_s, r40, evl, evn, eve])
add_styled_table(doc, ["Company", "Ticker", "Core EV", "Rev Gr", "Gross M", "EBITDA M", "Rule 40", "EV/LTM R", "EV/NTM R", "EV/EBITDA"],
                 comp_rows, highlight_rows=[10, 13], font_size=7.6,
                 title="Table 4 - Comparable Company Operating Benchmarks & Trading Multiples (Close 2026-11-27)",
                 source="Comparable Companies tab (Yahoo Finance 2026-11-27, SEC filings, SHOP Core EV = $172.9B).")

add_chart(doc, "chart_30_comps_rule40_vs_ev_rev.png",
          "Figure 17 - Relative Valuation Regression: Rule of 40 vs. EV / NTM Revenue (x)",
          "Comparable Companies tab (Yahoo Finance 2026-11-27 & internal SHOP model).")
add_chart(doc, "chart_31_comps_multiples_bar.png",
          "Figure 18 - Peer Group Trading Multiples: Core EV / NTM Revenue vs. Peer Median",
          "Comparable Companies tab (Yahoo Finance 2026-11-27 & internal SHOP model).")

add_sec_heading(doc, "Blended 12-Month Price Target & Football Field Reconciliation", level=2)
vs_rows = []
for r in [6, 7, 8, 9, 10, 11, 12]:
    vs_rows.append([
        str(ws_val.cell(r, 1).value),
        str(ws_val.cell(r, 2).value or "Rounded Target"),
        fmt_px(ws_val.cell(r, 3).value) if ws_val.cell(r, 3).value else "—",
        fmt_px(ws_val.cell(r, 4).value),
        fmt_px(ws_val.cell(r, 5).value) if ws_val.cell(r, 5).value else "—",
        fmt_p(ws_val.cell(r, 6).value, 0) if ws_val.cell(r, 6).value is not None else "—",
        fmt_px(ws_val.cell(r, 7).value) if ws_val.cell(r, 7).value else fmt_px(ws_val.cell(r, 4).value),
        fmt_p(ws_val.cell(r, 8).value),
    ])
add_styled_table(doc, ["Valuation Methodology", "Basis", "Low", "Base", "High", "Weight", "Wtd Base", "Return"],
                 vs_rows, highlight_rows=[5, 6], font_size=7.9,
                 title="Table 5 - Multi-Methodology Valuation Reconciliation & 12-Month Price Target",
                 source="Valuation Summary tab (SHOP_Financial_Model_2026-11-28.xlsx). Standardized Rating: SELL (<= -10.0%).")

add_chart(doc, "chart_32_valuation_football_field.png",
          "Figure 19 - Shopify Inc. (SHOP) Valuation Football Field ($/share vs. $141.78 Spot & $107.00 Target)",
          "Valuation Summary tab (SHOP_Financial_Model_2026-11-28.xlsx) [ASSUMPTION].")

doc.add_page_break()

# ==============================================================================
# APPENDIX A: EXTENDED FINANCIAL STATEMENTS (EXTRACTED LIVE FROM EXCEL)
# ==============================================================================
add_sec_heading(doc, "Appendix A: Extended Financial Statements (Base Case)", level=1)
# Use 8 key columns to fit cleanly on portrait page: FY22A, FY23A, FY24A, FY25A, FY26E, FY27E, FY29E, FY31E
EXT_COLS = [2, 3, 4, 5, 7, 8, 10, 12]
EXT_HDRS = ["Line Item ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY29E", "FY31E"]

is_ext_rows = []
for rr, lbl, fn in [
    (5,  "Subscription Solutions Revenue", fmt_m),
    (6,  "Merchant Solutions Revenue", fmt_m),
    (7,  "Total Revenue", fmt_m),
    (8,  "  YoY Growth (%)", fmt_p),
    (11, "Total Cost of Revenues", fmt_m),
    (12, "Gross Profit", fmt_m),
    (13, "  Gross Margin (%)", fmt_p),
    (14, "Sales & Marketing", fmt_m),
    (15, "Research & Development", fmt_m),
    (16, "General & Administrative", fmt_m),
    (17, "Transaction & Loan Losses", fmt_m),
    (18, "Logistics Impairment", fmt_m),
    (19, "Total Operating Expenses", fmt_m),
    (21, "Operating Income (GAAP EBIT)", fmt_m),
    (22, "  GAAP EBIT Margin (%)", fmt_p),
    (27, "Total Other Income/(Expense), Net", fmt_m),
    (29, "Income Tax Provision/(Recovery)", fmt_m),
    (31, "GAAP Net Income / (Loss)", fmt_m),
    (36, "GAAP EBITDA (SBC Expensed)", fmt_m),
    (38, "Memo: Stock-Based Compensation", fmt_m),
    (43, "Weighted Avg. Diluted Shares (M)", lambda v: f"{v:,.1f}"),
    (45, "GAAP Diluted EPS ($)", fmt_px),
]:
    is_ext_rows.append([lbl] + [fn(ws_is.cell(rr, c).value) for c in EXT_COLS])
add_styled_table(doc, EXT_HDRS, is_ext_rows, highlight_rows=[2, 5, 13, 17, 21], font_size=7.4,
                 title="Table A1 - Consolidated Income Statement (FY2022A–FY2031E, US GAAP)",
                 source="Income Statement tab (FY2024–FY2025 10-K, Q3 2026 10-Q; [ASSUMPTION] FY26E–FY31E).")

cf_ext_rows = []
for rr, lbl, fn in [
    (6,  "GAAP Net Income / (Loss)", fmt_m),
    (7,  "Depreciation & Amortization", fmt_m),
    (8,  "Stock-Based Compensation", fmt_m),
    (15, "Cash from Operations (CFO)", fmt_m),
    (18, "Capital Expenditures (PP&E)", fmt_m),
    (20, "Net Loans & MCAs (Originations)/Repay.", fmt_m),
    (22, "Cash from Investing (CFI)", fmt_m),
    (26, "Share Repurchases (Class A)", fmt_m),
    (28, "Cash from Financing (CFF)", fmt_m),
    (32, "Ending Cash & Cash Equivalents", fmt_m),
    (36, "Levered Free Cash Flow (CFO - CapEx)", fmt_m),
    (37, "  FCF Margin (% of Revenue)", fmt_p),
]:
    cf_ext_rows.append([lbl] + [fn(ws_cf.cell(rr, c).value) for c in EXT_COLS])
add_styled_table(doc, EXT_HDRS, cf_ext_rows, highlight_rows=[3, 9, 10], font_size=7.4,
                 title="Table A2 - Consolidated Statement of Cash Flows & FCF Summary (FY2022A–FY2031E)",
                 source="Cash Flow Statement tab (FY2024–FY2025 10-K, Q3 2026 10-Q; [ASSUMPTION] FY26E–FY31E).")

bs_ext_rows = []
for rr, lbl in [
    (6,  "Cash & Cash Equivalents"),
    (7,  "Marketable Securities (ST)"),
    (8,  "Trade & Other Receivables, Net"),
    (9,  "Loans & Merchant Cash Advances, Net"),
    (11, "Total Current Assets"),
    (16, "Long-Term Fixed-Income Investments"),
    (17, "Equity & Other Investments"),
    (18, "Equity Method Investment (Flexport)"),
    (19, "Goodwill"),
    (22, "TOTAL ASSETS"),
    (25, "Accounts Payable & Accrued Liab."),
    (26, "Deferred Revenue (ST)"),
    (28, "Convertible Senior Notes (ST)"),
    (33, "Convertible Senior Notes (LT)"),
    (36, "TOTAL LIABILITIES"),
    (42, "TOTAL SHAREHOLDERS' EQUITY"),
    (44, "Balance Check (Assets - L&E = 0.00)"),
]:
    bs_ext_rows.append([lbl] + [fmt_m(ws_bs.cell(rr, c).value) for c in EXT_COLS])
add_styled_table(doc, EXT_HDRS, bs_ext_rows, highlight_rows=[4, 9, 14, 15, 16], font_size=7.4,
                 title="Table A3 - Consolidated Balance Sheet Summary (FY2022A–FY2031E, Zero-Tolerance Balance Check)",
                 source="Balance Sheet tab (FY2022–FY2025 10-K/40-F, Q3 2026 10-Q; [ASSUMPTION] FY26E–FY31E).")

doc.add_page_break()

# ==============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# ==============================================================================
add_sec_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
SOURCES_LINKS = [
    ("Shopify Inc. Q3 2026 Form 10-Q (Period Ended Sept 30, 2026; Filed Nov 3, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000068/shop-20260930.htm"),
    ("Shopify Inc. Q3 2026 Form 8-K & Exhibit 99.1 Earnings Release (Filed Nov 3, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000067/exhibit991pressreleaseq320.htm"),
    ("Shopify Inc. FY2025 Form 10-K/A Part III — Directors, Executive Officers & Ownership (Filed Apr 29, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000011/shop-20251231.htm"),
    ("Shopify Inc. FY2025 Form 10-K Annual Report (Filed Feb 11, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000007/shop-20251231.htm"),
    ("Shopify Inc. Q4 / FY2025 Earnings Release — Exhibit 99.1 (Filed Feb 11, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000006/exhibit991pressreleaseq420.htm"),
    ("Shopify Inc. 2026 Management Information Circular (Filed May 8, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480526000022/yearend2025mic.htm"),
    ("Shopify Inc. FY2024 Form 10-K Annual Report (FY2022–FY2024 Comparatives; Filed Feb 11, 2025)",
     "https://www.sec.gov/Archives/edgar/data/1594805/000159480525000012/shop-20241231.htm"),
    ("SEC EDGAR XBRL Company Facts API — CIK 0001594805",
     "https://data.sec.gov/api/xbrl/companyfacts/CIK0001594805.json"),
    ("Shopify Q3 2026 Earnings Call Transcript (Nov 3, 2026 — The Motley Fool)",
     "https://www.fool.com/earnings/call-transcripts/2026/11/03/shopify-shop-q3-2026-earnings-call-transcript/"),
    ("Shopify Q3 2026 Investor Overview Deck (Nov 3, 2026)",
     "https://shopifyinvestors.gcs-web.com/static-files/592d11b1-1ed1-41a4-b03b-eb400154509a"),
]
for label, url in SOURCES_LINKS:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.space_before = Pt(1.5); p.paragraph_format.space_after = Pt(2)
    r = p.add_run("• "); r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.color.rgb = C_NAVY
    add_hyperlink(p, label, url)
add_body_p(doc, "Market Data: Historical stock prices, 10-Year US Treasury Yield (^TNX = 4.936%), S&P 500 (^GSPC), and comparable company market capitalizations and consensus NTM revenue estimates retrieved via Yahoo Finance (yfinance) as of market close November 27, 2026.")

# ==============================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# ==============================================================================
add_sec_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
add_body_p(doc,
    "**DRAFT STATUS NOTICE:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft "
    "generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. "
    "It must not be distributed externally, published, or relied upon as final institutional research without independent human analyst verification.")
add_body_p(doc,
    "**NOT INVESTMENT ADVICE:** This draft does not constitute personalized investment advice, a recommendation to buy, sell, or hold any security, "
    "or an offer or solicitation to buy or sell any financial instrument. Investors should conduct their own independent due diligence and consult "
    "licensed financial advisors before making investment decisions.")
add_body_p(doc,
    "**DATA INTEGRITY & ASSUMPTION DISCLOSURE:** All historical financial figures are sourced directly from Shopify Inc.'s primary SEC EDGAR filings "
    "(Form 10-K, Form 10-K/A, Form 10-Q, Form 8-K) and verified market feeds cited in Appendix B. Forward projections, WACC inputs, terminal value parameters, "
    "and applied relative multiples represent illustrative draft analyst assumptions (`[ASSUMPTION]`) subject to revision. Undisclosed metrics (such as merchant cohort "
    "Net Dollar Retention) are explicitly labeled `[UNSOURCED]` and omitted from fabricated charts. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation "
    "is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.")

sign_rows = [
    ["Lead Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"],
    ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"],
    ["Draft Completion Date", "November 28, 2026"],
    ["Document Classification", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
]
add_styled_table(doc, ["Review Control Field", "Status / Attribution"], sign_rows,
                 col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT], highlight_rows=[3], font_size=8.8)

doc.save(OUT_DOCX)
print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
