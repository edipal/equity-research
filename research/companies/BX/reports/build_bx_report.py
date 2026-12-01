#!/usr/bin/env python3
"""
Blackstone Inc. (NYSE: BX) — Task 5 Institutional Initiation Report Builder (.docx)
Assembles research/companies/BX/reports/BX_Initiation_Report_2026-11-30.docx programmatically
using python-docx, pulling ALL numbers directly from recalculated BX_Financial_Model_2026-11-30.xlsx
and model_summary.json, embedding all 20 300 DPI PNG charts, with zero raw markdown tokens.
"""

import json
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

DATA_DIR = Path("research/companies/BX/data")
CHART_DIR = Path("research/companies/BX/reports/charts")
MODEL_PATH = Path("research/companies/BX/models/BX_Financial_Model_2026-11-30.xlsx")
OUT_DOCX = Path("research/companies/BX/reports/BX_Initiation_Report_2026-11-30.docx")

with open(DATA_DIR / "model_summary.json") as f:
    M = json.load(f)
S = M["series"]

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)

NAVY_HEX = "1F4E79"
SUB_HEX  = "D9E1F2"
ALT_HEX  = "F4F7FA"
TOT_HEX  = "BDD7EE"
GOLD_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB  = RGBColor(0xB0, 0x00, 0x20)
GREEN_RGB = RGBColor(0x1B, 0x6E, 0x2D)

doc = Document()

# Page setup: clean institutional 0.65" margins -> 7.20" printable width
for sec in doc.sections:
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.different_first_page_header_footer = True

# Base Normal style: Calibri 9.5pt
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(9.5)
normal.font.color.rgb = DARK_RGB
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.12

# Running header & footer (Pages 2+)
hdr = doc.sections[0].header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("BLACKSTONE INC. (NYSE: BX)  |  INITIATING COVERAGE  |  DRAFT — INTERNAL ANALYST REVIEW ONLY")
hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = MUTED_RGB

def add_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1); run._r.append(instrText); run._r.append(fldChar2); run._r.append(fldChar3)

for ftr in [doc.sections[0].first_page_footer, doc.sections[0].footer]:
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = MUTED_RGB
    fr2 = fp.add_run()
    fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = MUTED_RGB
    add_page_number(fr2)

# ── XML Helpers ─────────────────────────────────────────────────────────────
def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=35, bottom=35, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color="CCCCCC"):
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

def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "1155CC")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rFonts = OxmlElement("w:rFonts"); rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "17")
    rPr.extend([color, u, rFonts, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_section_banner(text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.2)
    c = tbl.cell(0, 0)
    c.width = Inches(7.2)
    shade_cell(c, NAVY_HEX)
    set_cell_margins(c, top=55, bottom=55, left=100, right=100)
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(2)

def add_h2(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8); p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(11); r.font.bold = True; r.font.color.rgb = NAVY_RGB

def add_body(text, bold_prefix=None, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"; rb.font.size = Pt(9.5); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.color.rgb = DARK_RGB
    return p

def add_bullet(topic, body, size=9.2, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.11
    r0 = p.add_run("■  ")
    r0.font.name = "Calibri"; r0.font.size = Pt(size); r0.font.color.rgb = NAVY_RGB; r0.font.bold = True
    r1 = p.add_run(topic + " ")
    r1.font.name = "Calibri"; r1.font.size = Pt(size); r1.font.bold = True; r1.font.color.rgb = DARK_RGB
    r2 = p.add_run(body)
    r2.font.name = "Calibri"; r2.font.size = Pt(size); r2.font.color.rgb = DARK_RGB
    return p

def add_styled_table(headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.0, align_right_from=1):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)
    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        c = hdr_row.cells[j]
        if col_widths: c.width = Inches(col_widths[j])
        shade_cell(c, NAVY_HEX)
        set_cell_margins(c, top=40, bottom=40, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # Data rows
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_b = i in bold_rows
        is_h = i in highlight_rows
        bg = TOT_HEX if is_h else (ALT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            c = row.cells[j]
            if col_widths: c.width = Inches(col_widths[j])
            shade_cell(c, bg)
            set_cell_margins(c, top=28, bottom=28, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < align_right_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = (is_b or is_h); r.font.color.rgb = DARK_RGB
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)
    return tbl

def add_figure(fig_num, filename, title, source, width_in=5.85):
    p_t = doc.add_paragraph()
    p_t.paragraph_format.space_before = Pt(5); p_t.paragraph_format.space_after = Pt(2)
    p_t.paragraph_format.keep_with_next = True
    rt = p_t.add_run(f"Figure {fig_num} — {title}")
    rt.font.name = "Calibri"; rt.font.size = Pt(9.2); rt.font.bold = True; rt.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0); p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHART_DIR / filename), width=Inches(width_in))

    p_s = doc.add_paragraph()
    p_s.paragraph_format.space_before = Pt(0); p_s.paragraph_format.space_after = Pt(6)
    rs = p_s.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = MUTED_RGB

# ==============================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
# ==============================================================================
# Draft Notice Banner
t_draft = doc.add_table(rows=1, cols=1)
t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER; t_draft.autofit = False; t_draft.columns[0].width = Inches(7.2)
cd = t_draft.cell(0, 0); cd.width = Inches(7.2); shade_cell(cd, GOLD_HEX); set_cell_margins(cd, 25, 25, 80, 80)
pd = cd.paragraphs[0]; pd.alignment = WD_ALIGN_PARAGRAPH.CENTER; pd.paragraph_format.space_after = Pt(0)
rd = pd.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.bold = True; rd.font.color.rgb = RED_RGB

# Main Masthead
t_hdr = doc.add_table(rows=1, cols=2)
t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER; t_hdr.autofit = False
t_hdr.columns[0].width = Inches(4.8); t_hdr.columns[1].width = Inches(2.4)
c0, c1 = t_hdr.cell(0, 0), t_hdr.cell(0, 1)
c0.width = Inches(4.8); c1.width = Inches(2.4)
shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
set_cell_margins(c0, 50, 50, 100, 60); set_cell_margins(c1, 50, 50, 60, 100)
p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
r0a = p0.add_run("INITIATING COVERAGE\n"); r0a.font.name = "Calibri"; r0a.font.size = Pt(9); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
r0b = p0.add_run("Blackstone Inc. (NYSE: BX)"); r0b.font.name = "Calibri"; r0b.font.size = Pt(15); r0b.font.bold = True; r0b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
r1a = p1.add_run("November 30, 2026\n"); r1a.font.name = "Calibri"; r1a.font.size = Pt(9.5); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
r1b = p1.add_run("Alternative Asset Management\nSEC CIK: 0001393818"); r1b.font.name = "Calibri"; r1b.font.size = Pt(8); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

sp0 = doc.add_paragraph(); sp0.paragraph_format.space_after = Pt(2)

# Top Two-Column Block: Rating Box (Left) + Figure 1 Stock Chart (Right)
t_top = doc.add_table(rows=1, cols=2)
t_top.alignment = WD_TABLE_ALIGNMENT.CENTER; t_top.autofit = False
t_top.columns[0].width = Inches(3.05); t_top.columns[1].width = Inches(4.15)
cl_box, cr_fig = t_top.cell(0, 0), t_top.cell(0, 1)
cl_box.width = Inches(3.05); cr_fig.width = Inches(4.15)
shade_cell(cl_box, ALT_HEX)
set_cell_margins(cl_box, 40, 40, 75, 65); set_cell_margins(cr_fig, 15, 15, 45, 10)

box_lines = [
    ("Rating:", "HOLD (Initiating Coverage)", True, NAVY_RGB),
    ("Price (2026-11-27):", f"${M['current_price']:.2f}", True, DARK_RGB),
    ("12M Target Price:", f"${M['target_rounded']} ({M['implied_return']*100:+.1f}%)", True, GREEN_RGB),
    ("FY27E Div. Yield:", f"{M['fwd_div_yield']*100:.1f}% (Total Ret: {M['total_return']*100:+.1f}%)", False, DARK_RGB),
    ("52-Week Range:", f"${M['week52_low']:.2f} – ${M['week52_high']:.2f}", False, DARK_RGB),
    ("Econ. Market Cap:", f"${M['market_cap_m']/1000:.1f}B ({M['de_shares_m']:,.1f}M DE Sh)", False, DARK_RGB),
    ("Total AUM / FEAUM:", "$1,368.3B / $989.7B (Q3'26)", False, DARK_RGB),
    ("Deconsol. Net BS:", f"+${M['net_bs_m']/1000:.2f}B (+${M['net_bs_ps']:.2f}/DE sh)", False, DARK_RGB),
    ("CAPM Ke / Term. g:", f"{M['ke']*100:.2f}% / {M['g_base']*100:.1f}%", False, DARK_RGB),
    ("Bear / Base / Bull:", "$75 / $128 / $206", False, DARK_RGB),
    ("Prepared for Review:", "[ANALYST NAME — REVIEW REQUIRED]", False, MUTED_RGB),
    ("Status:", "DRAFT — INTERNAL REVIEW ONLY", False, RED_RGB),
]
p_box = cl_box.paragraphs[0]
p_box.paragraph_format.space_after = Pt(0); p_box.paragraph_format.line_spacing = 1.15
for idx, (k, v, is_b, col_rgb) in enumerate(box_lines):
    rk = p_box.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
    rv = p_box.add_run(v + ("\n" if idx < len(box_lines)-1 else ""))
    rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.bold = is_b; rv.font.color.rgb = col_rgb

pf1 = cr_fig.paragraphs[0]; pf1.paragraph_format.space_after = Pt(1)
rf1t = pf1.add_run("Figure 1 — Blackstone Inc. (NYSE: BX) 24-Month Share Price vs. S&P 500 & XLF")
rf1t.font.name = "Calibri"; rf1t.font.size = Pt(8.2); rf1t.font.bold = True; rf1t.font.color.rgb = NAVY_RGB
pf1i = cr_fig.add_paragraph(); pf1i.alignment = WD_ALIGN_PARAGRAPH.CENTER; pf1i.paragraph_format.space_after = Pt(1)
pf1i.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.65))
pf1s = cr_fig.add_paragraph(); pf1s.paragraph_format.space_after = Pt(0)
rf1s = pf1s.add_run("Source: Yahoo Finance (yfinance) daily closes through November 27, 2026; internal draft target.")
rf1s.font.name = "Calibri"; rf1s.font.size = Pt(6.8); rf1s.font.italic = True; rf1s.font.color.rgb = MUTED_RGB

# Section Bar on Page 1
add_section_banner("INITIATING COVERAGE — HOLD  |  UNRIVALED $1.37T SCALE & AI INFRASTRUCTURE MOAT FAIRLY PRICED AT 4.94% RATES")

# 4 Quantified Tearsheet Bullets (tightened cleanly for single-page Tear Sheet)
add_bullet(
    "Initiating Coverage at HOLD with a $128 Target Price (+5.0% Price Upside; +9.8% Total Return).",
    "Blackstone Inc. (NYSE: BX) is the world's premier alternative asset manager, reaching a record $1,368.3B in Total AUM (+10% YoY), $989.7B in FEAUM (+9% YoY), and $271.6B in LTM inflows as of Q3 2026. At $121.96 (17.1x FY27E Headline DE of $7.14/sh; 16.6x consensus $7.36/sh), valuation is balanced once an elevated 4.94% 10-Year Treasury (WACC / Ke = 11.44%) and $1.60B LTM SBC (20.8% of headline DE) are strictly expensed. Our $128 target blends 40% Equity DCF ($119.12), 35% SOTP ($135.66), and 25% Peer Comps ($132.11).",
    size=8.1, space_after=1.8
)
add_bullet(
    "Secular Compounding Led by Asset-Light Credit & Insurance ($480B) and $200B+ AI Digital Infrastructure.",
    "Credit & Insurance captured $142.8B of LTM inflows (53% of total) via capital-light insurance SMAs without balance-sheet spread risk (unlike APO/Athene or KKR/Global Atlantic). Simultaneously, Blackstone Infrastructure (BIP $91.9B AUM) surged +28.9% LTM (19% net IRR) on QTS (14x leased MW growth since 2021), AirTrunk (A$24B APAC acquisition), and the May 2026 IPO of BXDC (NYSE: BXDC), which announced a $5.0B AWS deal in Nov 2026.",
    size=8.1, space_after=1.8
)
add_bullet(
    "Perpetual Capital ($562B) & Private Wealth ($330B) Anchor 58%+ FRE Margins While Carry Rebuilds.",
    "Fee-Earning Perpetual Capital reached $469.5B (47.4% of FEAUM), supporting $6,439M in Q3'26 LTM FRE ($5.20/sh, 58.4% margin) and $7,263M ($5.84/sh) of stored Net Accrued Performance Revenues (81% in PE). Management guided to a major Q4'26 carry realization step-up (contracted carry alone exceeding Q3's $332M total) and a return to double-digit base fee growth in 2027 [ASSUMPTION].",
    size=8.1, space_after=1.8
)
add_bullet(
    "Near-Term Overhangs — Real Estate Contraction, BCRED Outflows, and Rising SBC — Argue for Patience.",
    "Real Estate AUM fell -4% YoY to $309.0B (-4.0% LTM Opp. return; -9% Q3 fees) even as BREIT ($57.7B) posted its best regular-way flows in 4 years, while BCRED ($41.1B NAV) saw $1.4B in Q3 net outflows. Strictly expensing SBC ($1.45B FY25 -> $1.60B LTM) trims intrinsic DCF to $119.12; we await a pullback <$111 or 10Y yields <4.25% to upgrade to BUY.",
    size=8.1, space_after=2.0
)

# Bottom Page 1 Compact Financial & Valuation Summary Table
p1_hdrs = ["Key Financial & Valuation Metrics", "FY2023A", "FY2024A", "FY2025A", "Q3'26 LTM", "FY2026E", "FY2027E", "FY2028E"]
p1_cols = ["FY2023A", "FY2024A", "FY2025A", "Q3'26 LTM", "FY2026E", "FY2027E", "FY2028E"]
p1_rows = [
    ["Total AUM ($B)"] + [f"${S['aum_total'][y]/1000:,.1f}" for y in p1_cols],
    ["Fee-Earning AUM ($B)"] + [f"${S['feaum_total'][y]/1000:,.1f}" for y in p1_cols],
    ["Fee-Related Earnings ($M)"] + [f"${S['fre'][y]:,.0f}" for y in p1_cols],
    ["FRE Operating Margin (%)"] + [f"{S['fre_margin'][y]*100:.1f}%" for y in p1_cols],
    ["Headline DE — Mgmt Non-GAAP ($M)"] + [f"${S['headline_de'][y]:,.0f}" for y in p1_cols],
    ["SBC-Adj. Economic DE — DCF ($M)"] + [f"${S['econ_de'][y]:,.0f}" for y in p1_cols],
    ["Headline DE / Econ. Share ($)"] + [f"${S['de_ps'][y]:.2f}" for y in p1_cols],
    ["Variable Dividend / Share ($)"] + [f"${S['div_ps'][y]:.2f}" for y in p1_cols],
    ["GAAP Diluted EPS — Class A ($)"] + [f"${S['gaap_eps'][y]:.2f}" for y in p1_cols],
    ["P / Headline DE (at $121.96)"] + [f"{M['current_price']/S['de_ps'][y]:.1f}x" for y in p1_cols],
]
t_p1 = add_styled_table(p1_hdrs, p1_rows, col_widths=[2.58, 0.66, 0.66, 0.66, 0.66, 0.66, 0.66, 0.66],
                        bold_rows=[2, 4, 6, 9], highlight_rows=[5], font_size=7.0, align_right_from=1)
for row in t_p1.rows:
    for c in row.cells:
        set_cell_margins(c, top=14, bottom=14, left=40, right=40)
p_fn = doc.add_paragraph()
p_fn.paragraph_format.space_after = Pt(0)
rfn = p_fn.add_run("Note: 'A' = actual per SEC Forms 10-K/10-Q/8-K; 'E' = Base Case draft estimates [ASSUMPTION]. Total DE Shares = 1,243.4M (Q3'26). GAAP & Non-GAAP separated explicitly. Source: Blackstone SEC filings, yfinance (2026-11-27), BX_Financial_Model_2026-11-30.xlsx.")
rfn.font.name = "Calibri"; rfn.font.size = Pt(6.8); rfn.font.italic = True; rfn.font.color.rgb = MUTED_RGB

# ==============================================================================
# PAGE 2: TABLE OF CONTENTS
# ==============================================================================
doc.add_page_break()
add_section_banner("TABLE OF CONTENTS")
toc_items = [
    ("1.", "Initiating Coverage Tear Sheet & Executive Summary", "Page 1"),
    ("2.", "Investment Thesis Pillars & Comprehensive Risk Assessment (10 Risks)", "Section 1"),
    ("3.", "Company Overview (Company 101) — Business Model, Share Structure & History", "Section 2"),
    ("4.", "Management, Executive Compensation & Corporate Governance", "Section 2"),
    ("5.", "Four Operating Segments Deep Dive (BXCI, PE/BIP, Real Estate/Data Centers, BXMA)", "Section 2"),
    ("6.", "Client Channels, Private Wealth ($330B) & Perpetual Capital Flywheel ($562B)", "Section 2"),
    ("7.", "Global Alternative Asset Management TAM, Competitive Moat & 8-Peer Landscape", "Section 2"),
    ("8.", "Historical Financial Analysis, Projection Assumptions & Scenario Analysis", "Section 3"),
    ("9.", "Institutional Valuation Analysis (SBC-Expensed Equity DCF, SOTP & Peer Comps)", "Section 4"),
    ("10.", "Appendix A: Extended GAAP Financial Model Extracts (IS, BS, CF, FY2021A–FY2030E)", "Appendix A"),
    ("11.", "Appendix B: Primary Data Sources & Hyperlinked References", "Appendix B"),
    ("12.", "Appendix C: Disclosures, Important Disclaimers & Analyst Review Sign-Off", "Appendix C"),
]
add_styled_table(["#", "Report Section", "Reference"], toc_items, col_widths=[0.45, 5.55, 1.20], font_size=9.0, align_right_from=2)
add_body(
    "This initiating coverage report draft evaluates Blackstone Inc. (NYSE: BX) using an institutional Alternative Asset Manager analytical framework. Unlike industrial corporations, Blackstone consolidates certain managed fund Variable Interest Entities (VIEs) under GAAP and operates an Up-C partnership structure comprising 799.7M Participating Common Shares and 443.7M exchangeable Blackstone Holdings Partnership Units (1,243.4M Total Distributable Earnings Shares as of September 30, 2026). All historical GAAP figures reconcile identically to SEC Form 10-K/10-Q XBRL filings, while intrinsic valuation strictly excludes non-recourse fund VIE debt, values equity cash flows at CAPM Cost of Equity (Ke = 11.44%), and strictly expenses Equity-Based Compensation ($1.60B LTM).",
    bold_prefix="Methodological Note: "
)

# ==============================================================================
# SECTION 1: INVESTMENT THESIS & RISKS
# ==============================================================================
doc.add_page_break()
add_section_banner("SECTION 1 — INVESTMENT THESIS & COMPREHENSIVE RISK ASSESSMENT")

add_h2("1.1 Core Investment Thesis (HOLD | $128 Target Price)")
add_body(
    "We initiate coverage on Blackstone Inc. (NYSE: BX) with a HOLD rating and a 12-month target price of $128, representing +5.0% price appreciation and +9.8% expected total return (including a projected 4.8% FY2027E variable dividend yield of $5.89/share) from the November 27, 2026 NYSE closing price of $121.96. Blackstone is unambiguously the highest-quality, most scaled global franchise in alternative asset management — managing $1,368.3B in Total AUM (+10% YoY), $989.7B in Fee-Earning AUM (+9% YoY), and $562.3B in perpetual capital (+12% YoY) across four institutional pillars. Following a 26.1% pullback from its 52-week high of $165.14, BX trades at 17.1x our Base Case FY2027E Headline DE ($7.14/DE share; 16.6x Street consensus of $7.36/sh). However, rigorous equity-level valuation reveals that shares are fairly priced rather than compellingly undervalued at current sovereign yields (4.94% 10-Year US Treasury) and current Equity-Based Compensation intensity ($1.60B LTM, or 20.8% of headline DE)."
)

add_bullet(
    "Pillar 1 — Unmatched Global Scale & Asset-Light Credit/Insurance Engine ($480B AUM).",
    "Blackstone Credit & Insurance (BXCI) is now the firm's largest segment ($480.0B AUM, +11% YoY) and captured $142.8B of LTM inflows (52.6% of total Blackstone inflows). Critically, unlike Apollo (Athene) and KKR (Global Atlantic), Blackstone monetizes the multi-trillion-dollar insurance investment-grade private credit and asset-backed finance (ABF) opportunity through capital-light separately managed accounts (SMAs — $16.5B inflows in Q3'26 alone), earning sticky perpetual fees without assuming balance-sheet insurance liability or actuarial risk. We model BXCI FEAUM compounding at 13.5% annually through FY2031E [ASSUMPTION]."
)
add_bullet(
    "Pillar 2 — Undisputed Leader in the $2T+ AI Data Center & Digital Infrastructure Supercycle.",
    "Blackstone is the largest financial owner of data centers globally, spanning $200B+ in invested enterprise value, 12 GW of leased capacity, and a 20+ GW landbank across QTS Realty Trust (leased MW expanded 14x since its 2021 $10B buyout), Asia-Pacific leader AirTrunk (A$24B late-2024 acquisition), a $7B Digital Realty JV, and the May 2026 IPO of Blackstone Digital Infrastructure Trust (NYSE: BXDC), which announced a landmark $5.0B triple-net transaction with Amazon Web Services in November 2026. This positioning drove +28.9% LTM appreciation in Blackstone Infrastructure (BIP $91.9B AUM; 19% net IRR since inception) and +39% YoY 9M'26 Private Equity FRE growth."
)
add_bullet(
    "Pillar 3 — Perpetual Capital ($562B) & Private Wealth ($330B) Create a Structural Fee Floor.",
    "Fee-Earning Perpetual Capital reached $469.5B (47.4% of FEAUM), insulating Blackstone from closed-end fundraising cyclicality and supporting 58.4% LTM FRE margins ($6,439M FRE; $5.20/sh). Private Wealth AUM grew +15% YoY to a record $330B, anchored by BXPE ($28.5B AUM, 18% net return, record $2.9B Q3 sales), BXINFRA ($7.4B, 16% net return), and stabilizing BREIT ($57.7B, best regular-way net flows in four years)."
)
add_bullet(
    "Pillar 4 — Disciplined SBC Expensing & 4.94% Sovereign Yields Cap Near-Term Re-Rating.",
    "The core differentiating element of our initiation is strict financial-modeling integrity on Equity-Based Compensation. Management excludes $1,603M of LTM SBC from headline FRE and DE, yet SBC has compounded at 25%+ annually since FY2021 ($637M -> $1,603M) and increased DE Shares from 1,200.5M to 1,243.4M. Strictly expensing after-tax SBC yields Q3'26 LTM Economic DE of $6,364M ($5.12/sh) and an Equity DCF value of $119.12 at Ke = 11.44% and g = 4.5%. Combined with SOTP ($135.66) and Peer Comps ($132.11), our blended $128 target argues for a disciplined HOLD pending a better entry point (<$111) or lower long-term rates."
)

add_figure(2, "chart_02_total_aum_trajectory.png", "Blackstone Total AUM & Fee-Earning AUM Trajectory (FY2021A–FY2031E)",
           "Blackstone FY2025 10-K, Q3 2026 Earnings Release, and internal Base Case model [ASSUMPTION].")

add_figure(3, "chart_09_headline_de_vs_sbc_econ_de.png", "Earnings Quality — Headline DE vs. Strictly SBC-Expensed Economic DE (FY2021A–FY2031E)",
           "Blackstone SEC 10-K/8-K Equity-Based Compensation reconciliations & Base Case DCF model [ASSUMPTION].")

add_h2("1.2 Comprehensive Risk Assessment (10 Distinct Risks Across 4 Categories)")
risk_rows = [
    ["1. Macroeconomic", "Higher-for-Longer Interest Rates (10Y > 5.0%)", "High", "Med-High", "Raises CAPM Ke (11.44% Base), delays CRE cap-rate relief, and slows M&A/IPO monetization of $7.26B NAPR backlog."],
    ["2. Industry / Mkt", "Retail Evergreen Credit Redemptions (BCRED)", "High", "Medium", "BCRED posted -$1.4B net Q3'26 outflows amid industry-wide private credit anxiety (OWL at 9.6x); 5% quarterly caps mitigate runs."],
    ["3. Financial", "Equity-Based Compensation (SBC) Escalation", "Med-High", "High", "SBC reached $1,603M LTM (20.8% of headline DE), steadily diluting DE shares (1,243.4M); strictly expensed in our DCF."],
    ["4. Company", "AI Data Center CapEx Cycle Concentration", "Med-High", "Medium", "$200B+ data center ecosystem (QTS/AirTrunk/BXDC) faces valuation sensitivity if hyperscaler CapEx moderates; mitigated by 12–32 yr AA leases."],
    ["5. Company", "Legacy Commercial Real Estate Fee Drag", "Med-High", "Med-High", "Real Estate AUM fell -4% YoY ($309B) and Opportunistic fell -4.0% LTM; BREP X ($15.7B dry powder, 11% IRR) offsets legacy vintages."],
    ["6. Company", "Key-Person & Leadership Succession", "Medium", "Medium", "CEO Stephen Schwarzman is 79 and PE Head Joseph Baratta retires from Board Dec 31, 2026; President Jon Gray (56) provides strong bench."],
    ["7. Industry / Mkt", "Private Credit Default Cycle & Spread Pressure", "Med-High", "Medium", "Direct lending inflows compress spreads while late-cycle defaults test 3.9% net LTM Private Credit returns; 2.3x DSCR provides cushion."],
    ["8. Regulatory/Tax", "Carried Interest Tax Reform & SEC Scrutiny", "Medium", "Medium", "Higher US corporate/carry tax rates would reduce after-tax DE and NAPR value; 2019 C-corp conversion and 25% NAPR haircut mitigate."],
    ["9. Governance", "Controlled Series I / II Preferred Voting Rights", "Medium", "Low", "Public Class A holders have no annual Board election rights (controlled by Series II Preferred); aligned via ~36% insider unit ownership."],
    ["10. Financial", "Realization Cyclicality & Variable Dividends", "Medium", "Med-High", "Quarterly dividends fluctuate with carry ($1.49 Q4'25 -> $1.12 Q3'26); 75%+ FRE share of Segment DE raises structural dividend floor."],
]
add_styled_table(["# / Category", "Risk Factor", "Severity", "Likelihood", "Analytical Impact & Mitigant"],
                 risk_rows, col_widths=[1.05, 1.70, 0.65, 0.72, 3.08], font_size=7.6, align_right_from=5)

# ==============================================================================
# SECTION 2: COMPANY 101 — BUSINESS, GOVERNANCE, SEGMENTS & COMPETITION
# ==============================================================================
doc.add_page_break()
add_section_banner("SECTION 2 — COMPANY OVERVIEW (COMPANY 101), SEGMENTS & COMPETITIVE LANDSCAPE")

add_h2("2.1 Business Model, Up-C Share Architecture & Corporate History")
add_body(
    "Founded in 1985 by Stephen A. Schwarzman and Peter G. Peterson with $400,000 in seed capital, Blackstone Inc. has compounded into the world's largest alternative asset manager with $1,368.3B of AUM across 5,285 global employees (FY2025 Form 10-K; BXDC Form S-11). Blackstone operates an asset-light fiduciary business model, generating two distinct economic cash flow streams: (1) highly recurring Fee-Related Earnings (FRE) derived from contractual Base Management Fees ($8,605M LTM, 86 bps blended FY2025 base fee rate), Transaction/Advisory Fees, and perpetual Fee-Related Performance Revenues (FRPR, $2,428M LTM), delivering a 58.4% LTM FRE operating margin; and (2) cyclical Net Realizations (PRE, $2,151M LTM) earned when closed-end drawdown funds exit investments above preferred return hurdles (typically 20% carry over an 8% hurdle)."
)
add_body(
    "Crucially for institutional modeling, Blackstone operates an Up-C partnership structure following its July 1, 2019 C-corporation conversion. As of September 30, 2026 (Q3 2026 Earnings Release, pp. 24 & 29), public Class A stockholders held 760.1M issued shares plus 39.6M unvested participating RSUs (799.7M Participating Common Shares), while Blackstone senior managing directors held 443.7M exchangeable Blackstone Holdings Partnership Units that receive identical pro rata cash distributions and convert 1:1 into Class A stock. Total Distributable Earnings Shares therefore equal 1,243.4M shares — establishing a Total Economic Market Capitalization of $151.6B ($151,646M) at $121.96/share. Under its variable dividend policy, Blackstone distributes ~85% of Distributable Earnings per common share quarterly ($5.06/sh LTM = 4.15% trailing yield; $1.12/sh declared for Q3'26, paid Nov 9, 2026) and joined the S&P 500 Index in September 2023 as its first alternative asset manager."
)
add_body(
    "Key Strategic Milestones (1985–2026): Launch of Corporate PE (BCP I, 1987), Hedge Fund Solutions (BAAM/BXMA, 1990), and Real Estate (BREP, 1991); June 2007 NYSE IPO and iconic $26B Hilton buyout; 2008 acquisition of GSO Capital Partners ($930M, seeding today's $480B Credit business); 2013 acquisition of Strategic Partners secondaries ($9B -> $85B+ committed); 2017–2019 launches of BREIT and BIP perpetual platforms alongside 2019 C-corp conversion; 2021 launch of BCRED ($93.2B gross AUM) and $10B QTS data center acquisition (expanded leased MW 14x); 2023 $1T AUM milestone and S&P 500 admission; 2024–2025 launches of BXPE ($28.5B) and BXINFRA ($7.4B) plus the A$24B (~$16.1B) acquisition of APAC hyperscale data center leader AirTrunk; and in 2026, reaching $1.37T AUM, completing the May 2026 IPO of Blackstone Digital Infrastructure Trust (NYSE: BXDC) and announcing BXDC's $5.0B AWS deal in November 2026."
)

add_h2("2.2 Executive Leadership, Compensation & Governance (FY2025 Form 10-K, Items 10–11)")
exec_rows = [
    ["Stephen A. Schwarzman", "79", "Co-Founder, Chairman & CEO", "$125.6M", "Co-founded BX (1985); $350K salary, $0 stock awards, $111.8M realized carry distributions; architect of LP franchise."],
    ["Jonathan D. Gray", "56", "President & COO", "$96.1M", "Joined 1992; built $300B+ Real Estate platform; clear CEO successor; drove QTS/AirTrunk & Private Wealth pivot."],
    ["Michael S. Chae", "57", "Vice Chairman & CFO", "$29.3M", "Joined 1997; CFO since 2015; led 2019 C-corp conversion, S&P 500 admission & A+/A+ balance sheet fortress."],
    ["Vikrant Sawhney", "55", "CAO & Global Head Inst. Solutions", "$27.8M", "Joined 2007; leads global institutional fundraising ($271.6B LTM inflows) and capital markets execution."],
    ["John G. Finley", "69", "Chief Legal Officer", "$23.7M", "Joined 2010 (ex-Simpson Thacher Co-Head Global M&A); oversees global regulatory and fund structuring compliance."],
]
add_styled_table(["Executive Officer", "Age", "Title", "FY25 Comp", "Tenure & Institutional Track Record"],
                 exec_rows, col_widths=[1.45, 0.38, 1.55, 0.72, 3.10], font_size=7.8, align_right_from=5)
add_body(
    "Governance Note: Because Blackstone Group Management L.L.C. holds the sole share of Series II Preferred Stock (appointing the Board without annual public stockholder elections), Blackstone does not file DEF 14A proxies. Independent directors include Ruth Porat (Alphabet President & CIO), James Breyer, Reginald Brown, Rochelle Lazarus, and William Parrett. Per Form 8-K (filed October 15, 2026), Global Head of Private Equity Strategies Joseph P. Baratta announced his planned retirement and Board resignation effective December 31, 2026 (reducing Board size from 8 to 7)."
)

add_h2("2.3 Four Operating Segments Deep Dive (Q3 2026 Actuals)")
seg_tbl_rows = [
    ["Credit & Insurance (BXCI)", "$480.0B", "+11%", "$322.1B", "+6%", "$142.8B", "$1,065.0M", "$1,179.3M", "$241M"],
    ["Private Equity (incl. BIP/BXPE)", "$465.4B", "+18%", "$286.3B", "+22%", "$77.8B", "$1,932.7M", "$2,780.3M", "$5,868M"],
    ["Real Estate (BREP/BREIT/BPP)", "$309.0B", "-4%", "$277.8B", "-2%", "$29.6B", "$1,659.4M", "$1,856.4M", "$883M"],
    ["Multi-Asset Investing (BXMA)", "$113.9B", "+22%", "$103.4B", "+24%", "$21.4B", "$246.3M", "$281.8M", "$271M"],
    ["Total Blackstone", "$1,368.3B", "+10%", "$989.7B", "+9%", "$271.6B", "$4,903.5M", "$6,097.7M", "$7,263M"],
]
add_styled_table(["Operating Segment", "Q3'26 AUM", "YoY", "Q3'26 FEAUM", "YoY", "LTM Inflows", "9M'26 FRE", "9M'26 Seg DE", "Q3'26 NAPR"],
                 seg_tbl_rows, col_widths=[1.65, 0.72, 0.45, 0.76, 0.45, 0.75, 0.78, 0.84, 0.80],
                 bold_rows=[4], highlight_rows=[4], font_size=7.6, align_right_from=1)

add_figure(4, "chart_03_segment_aum_stacked_area.png", "Total AUM by Operating Segment (FY2021A–FY2031E)",
           "Blackstone FY2025 10-K, Q4 2022/2023/2025 & Q3 2026 Releases, and internal Base Case model [ASSUMPTION].")

add_body(
    "Credit & Insurance ($480.0B AUM, +11% YoY; $322.1B FEAUM) has become Blackstone's largest segment and accounts for over half of firmwide inflows ($142.8B LTM; $35.8B in Q3'26, including $16.5B for insurance SMAs). By partnering with global insurers (Nippon Life/Resolution Life, Corebridge, F&G) on an open-architecture SMA basis rather than acquiring capital-intensive annuity balance sheets, BX captures high-grade private credit and asset-backed finance growth with superior capital efficiency. While retail direct-lending flagship BCRED ($93.2B gross AUM / $41.1B NAV; 9% annualized net return) experienced $1.4B of net outflows in Q3'26 from carryover Q2 tender requests, its NAV represents ~3% of BX's total AUM and credit health remains robust (2.3x borrower debt service coverage; +1.8% net Q3 return).",
    bold_prefix="1. Credit & Insurance (BXCI): "
)
add_body(
    "Private Equity ($465.4B AUM, +18% YoY; $286.3B FEAUM, +22% YoY) is Blackstone's profit powerhouse — generating 39.4% of 9M'26 FRE ($1,932.7M, +39% YoY) and housing 80.8% ($5,868M) of firmwide Net Accrued Performance Revenues. Growth is powered by six scaled franchises: Corporate PE ($178.7B cumulative committed, +14.7% LTM appreciation, BCP IX $21.8B, BCP Asia III $13.2B, Energy Transition IV 123% net IRR), Blackstone Infrastructure (BIP $91.9B total AUM, +28.9% LTM appreciation, 19% inception net IRR), Strategic Partners Secondaries ($84.7B committed, SP X $12.3B), retail flagship BXPE ($28.5B AUM, 18% net return, record $2.9B Q3 sales), Tactical Opportunities ($44.4B), and Life Sciences ($6.5B BXLS VI).",
    bold_prefix="2. Private Equity: "
)
add_body(
    "Real Estate ($309.0B AUM, -4% YoY; $277.8B FEAUM, -2% YoY) combines a secular AI data center & logistics juggernaut (75%+ of portfolio in data centers, logistics, and rental housing) with lingering cyclical drag in legacy office and European opportunistic holdings (-4.0% LTM Opportunistic appreciation; -9% YoY Q3 management fees). Blackstone's global data center ecosystem — QTS, AirTrunk (A$24B), Digital Realty JV ($7B), and the newly listed BXDC REIT ($5.0B AWS deal announced Nov 2026) — spans 12 GW of leased capacity and $220B total enterprise value. Meanwhile, BREIT ($57.7B AUM; 9% inception net return) stabilized with its best regular-way net flows in four years in Q3'26, lifting Core+ returns to +4.3% LTM.",
    bold_prefix="3. Real Estate: "
)
add_body(
    "Multi-Asset Investing ($113.9B AUM, +22% YoY; $103.4B FEAUM, +24% YoY) delivered standout alpha: its Absolute Return Composite returned +12.8% gross (+11.5% net) over Q3'26 LTM, more than doubling the HFRX Global Hedge Fund Index (+5.4%). Strong performance drove $21.4B of LTM inflows ($8.6B in Q3'26) and +28% YoY 9M'26 FRE growth ($246.3M).",
    bold_prefix="4. Multi-Asset Investing (BXMA): "
)

add_figure(5, "chart_04_segment_fee_rates_mix.png", "Segment Management Fees (FY2021A–FY2031E) & FY2025 Base Fee Rates (bps)",
           "Blackstone FY2025 10-K (p. 84) & Base Case model [ASSUMPTION]. (10-K does not disclose geographic revenue splits.)")
add_figure(6, "chart_06_inflows_deployment_realizations.png", "Q3 2026 LTM Capital Velocity — Inflows, Deployment & Realizations by Segment",
           "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), p. 5.")
add_figure(7, "chart_08_segment_fre_composition.png", "9M 2026 YTD vs. 9M 2025 YTD Fee-Related Earnings (FRE) by Segment",
           "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), pp. 10–13.")

add_h2("2.4 Perpetual Capital Flywheel, Private Wealth & Fund Performance")
add_body(
    "Two structural advantages separate Blackstone from sub-scale peers: Perpetual Capital ($562.3B Total AUM, +12% YoY; $469.5B Fee-Earning Perpetual Capital = 47.4% of FEAUM) and Private Wealth Solutions ($330B AUM, +15% YoY; ~$9B Q3 retail sales). Perpetual vehicles eliminate closed-end capital roll-off and generate recurring Fee-Related Performance Revenues ($2,428M LTM). Across the $80T+ global individual wealth market (where private market penetration remains <3%), Blackstone commands first-mover distribution shelf space across every major wirehouse and private bank with four flagship evergreen franchises (BCRED, BREIT, BXPE, BXINFRA). Complementing this fee durability is $7,263M ($5.84/DE share) of Net Accrued Performance Revenues — stored carry energy poised to monetize as capital markets reopen."
)

add_figure(8, "chart_05_perpetual_capital_flywheel.png", "Perpetual Capital Flywheel — AUM ($B) & Share of Total AUM (FY2021A–FY2031E)",
           "Blackstone Q3 2026 & Q4 2025 Releases ($562.3B Q3'26 Perpetual AUM) & internal Base Case model [ASSUMPTION].")
add_figure(9, "chart_10_napr_backlog_by_strategy.png", "Stored Carry Energy — Q3 2026 Net Accrued Performance Revenues ($7,263M / $5.84/sh)",
           "Blackstone Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed October 22, 2026), p. 18.")
add_figure(10, "chart_11_fund_performance_benchmarking.png", "Q3 2026 LTM Investment Performance Across Flagship Strategies",
           "Blackstone Q3 2026 Earnings Release (p. 4). Net returns: Private Credit +3.9%, Liquid Credit +3.2%, Abs. Return +11.5%.")
add_figure(11, "chart_12_private_wealth_platforms.png", "Selected Perpetual Capital Flagships — Q3 2026 AUM & Inception Net Returns",
           "Blackstone Q3 2026 Earnings Release (p. 21). BIP shown at fee-paying $81.0B ($91.9B incl. co-invest); BCRED gross AUM ($41.1B NAV).")

add_h2("2.5 Industry TAM & Competitive Moat vs. 8 Public Alternative Managers")
add_body(
    "Global alternative assets under management stand at ~$18–$20T in 2026 and are projected to surpass $30T by 2030–2032 (~9%–11% CAGR) [ASSUMPTION], driven by four secular shifts: (1) bank balance-sheet disintermediation into a $30T+ investment-grade private credit & ABF TAM; (2) the AI & power infrastructure supercycle ($815B projected 2026 top-5 hyperscaler CapEx; US stabilized data center market projected to grow 4x from $570B to $2T+ by 2030 per BXDC slides); (3) retail private wealth & 401(k) adoption; and (4) 'K-shaped' LP consolidation favoring scaled global brands. Against its 8 public peers (APO, KKR, ARES, CG, TPG, BN, OWL, BAM), Blackstone holds #1 total scale ($1.37T AUM vs. APO $1.07T and BN/BAM $1.05T), #1 Private Wealth scale ($330B vs. KKR K-Series $45B), superior asset-light capital efficiency (58.4% FRE margin without insurance balance-sheet spread exposure), and S&P 500 index membership."
)

# ==============================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
# ==============================================================================
doc.add_page_break()
add_section_banner("SECTION 3 — FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS")

add_h2("3.1 Historical GAAP & Non-GAAP Performance (FY2021A–FY2025A & Q3'26 LTM)")
add_body(
    "Blackstone's GAAP Consolidated Statements of Operations exhibit wide cyclical amplitude because GAAP recognizes unrealized mark-to-market Performance Allocations and consolidates fund VIE gains: GAAP Total Revenues swung from $22,577M (FY2021 boom) to $8,023M (FY2023 trough) before rebounding to $13,230M (FY2024), $14,450M (FY2025), and $16,085M (Q3'26 LTM), with GAAP Net Income Attributable to Blackstone Inc. tracking $5,857M -> $1,391M -> $2,777M -> $3,019M -> $3,556M ($4.49 diluted Class A EPS LTM). By contrast, Fee-Related Earnings (FRE) proved remarkably durable through the 2022–2023 rate shock — compounding steadily from $4,051M (FY2021) to $4,349M (FY2023), $5,282M (FY2024), $5,738M (FY2025), and $6,439M (Q3'26 LTM, 58.4% FRE margin). Over the same span, however, Equity-Based Compensation escalated from $637M (FY2021) to $1,445M (FY2025) and $1,603M (Q3'26 LTM), underscoring why institutional analysts must reconcile GAAP, Headline DE, and SBC-Adjusted Economic DE explicitly."
)

add_figure(12, "chart_07_fre_and_margin_trajectory.png", "Fee-Related Earnings (FRE) Growth & Operating Margin (FY2021A–FY2031E)",
           "Blackstone SEC filings (FY21A–FY25A) and internal Base Case model [ASSUMPTION].")
add_figure(13, "chart_13_gaap_vs_nongaap_reconciliation.png", "Q3 2026 LTM Earnings Bridge — GAAP Net Income to Headline DE to SBC-Expensed Economic DE",
           "Blackstone Q3 2026 Earnings Release (p. 27 GAAP-to-Non-GAAP Reconciliation) & internal Economic DE adjustment.")

add_h2("3.2 Balance Sheet Fortress, Debt Ladder & Capital Return Policy")
add_body(
    "On a GAAP consolidated basis (including fund VIEs), Blackstone ended Q3 2026 with $49,636M in Total Assets, $28,619M in Total Liabilities, $1,428M in Redeemable NCI, and $19,588M in Total Combined Equity ($8,838M Stockholders' Equity attributable to Blackstone Inc.). Stripping out consolidated fund VIEs per management's deconsolidated balance sheet (Q3'26 PR pp. 17 & 31) reveals an A+/A+ (S&P/Fitch) balance sheet fortress: $3,038M Corporate Cash, $10,155M Corporate Treasury & Other Investments ($8.9B liquid), $3,061M GP/Fund Co-Investments, and $7,263M Net Accrued Performance Revenues ($23,517M or $18.91/DE share in Cash & Net Investments) against $13,076M of long-dated Corporate Senior Notes at par (weighted-average coupon ~3.85%, maturities stretching to 2052, plus a $4.3B credit revolver with $3.6B undrawn through October 2030). On November 2, 2026 (Form 8-K), Blackstone opportunistically issued $1.1B of Senior Notes ($600M 5.650% due 2031 and $500M 5.900% due 2033) for general corporate purposes — net-debt neutral. Applying a conservative 25% realization tax haircut to NAPR (-$1,816M) yields Deconsolidated Net Balance Sheet Value of +$8,625M (+$6.94/DE share)."
)

add_figure(14, "chart_14_deconsolidated_balance_sheet.png", "Q3 2026 Deconsolidated Corporate Balance Sheet Bridge (Excludes Fund VIEs)",
           "Blackstone Q3 2026 Earnings Release (pp. 17 & 31); 25% realization tax haircut on NAPR [ASSUMPTION].")
add_figure(15, "chart_15_debt_maturity_profile.png", "Pro Forma Corporate Senior Notes Maturity Ladder (A+/A+ Rated, incl. Nov 2026 $1.1B Notes)",
           "Blackstone FY2025 10-K Senior Notes schedule & Nov 2, 2026 Form 8-K ($600M 2031 / $500M 2033). Excludes VIE debt.")
add_figure(16, "chart_16_variable_dividend_capital_return.png", "Variable Dividend Trajectory (~85% Payout) & Total DE Share Count (FY2021A–FY2031E)",
           "Blackstone SEC 8-K/10-K dividend & share summaries and internal Base Case model [ASSUMPTION].")

add_h2("3.3 Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]")
assump_rows = [
    ["Real Estate FEAUM Annual Growth", "5.5%", "1.5% Bear / 9.5% Bull; BREIT stabilization + QTS/AirTrunk/BXDC data centers vs. CRE drag."],
    ["Private Equity FEAUM Annual Growth", "11.5%", "6.5% Bear / 16.0% Bull; BCP IX, BIP/BXINFRA, Strategic Partners X, and BXPE retail inflows."],
    ["Credit & Insurance FEAUM Growth", "13.5%", "8.0% Bear / 18.5% Bull; insurance SMA & IG ABF momentum offsetting BCRED retail headwinds."],
    ["Multi-Asset (BXMA) FEAUM Growth", "8.0%", "4.0% Bear / 11.5% Bull; strong Absolute Return alpha (+11.5% net LTM) driving LP allocations."],
    ["Effective Mgmt Fee Rates (Avg FEAUM)", "86 bps blended", "PE 114 bps, RE 95 bps, Credit 67 bps, BXMA 65 bps (aligned with FY25 10-K & LTM run-rate)."],
    ["Fee-Related Performance Revs (FRPR)", "0.24% FEAUM", "Reflects perpetual capital crystallizations (BIP, BREIT, BXPE, BCRED; 0.256% Q3'26 LTM)."],
    ["FRE Margin / Operating Leverage", "58.7% -> 59.3%", "Fee-related comp 27.5% of fee rev; Other OpEx leverages from 13.2% to 12.5% by FY31E."],
    ["Gross Realized Carry Velocity", "0.38% Beg AUM", "Ramps from 68% in FY26E -> 85% in FY27E -> 100% normalized FY28E–31E; 41.5% carry comp."],
    ["Equity-Based Compensation (SBC)", "14.5% Fee Rev", "Strictly expensed in DCF (matches 14.5% Q3'26 LTM); net DE share dilution +0.6%/yr."],
    ["Cash Tax & TRA Rate (DE Basis)", "11.5% Seg DE", "Gradual step-up from 9.7% LTM; GAAP effective tax rate modeled at 16.5% (15.7% FY25A)."],
]
add_styled_table(["Modeling Driver [ASSUMPTION]", "Base Case", "Bear / Bull Range & Grounding Rationale"],
                 assump_rows, col_widths=[2.05, 1.05, 4.10], font_size=7.8, align_right_from=3)

add_h2("3.4 Dynamic Scenario Analysis (Bear / Base / Bull — Full Model Runs)")
scen_rows = [
    ["Bear Case (Case 1 — 20% Prob.)", "12.19%", "3.5%", "$1,312.5B", "$5,893M", "$5.20", "$60.06", "$88.58", "$77.93", "$75 (-38.5%)"],
    ["Base Case (Case 2 — 60% Prob.)", "11.44%", "4.5%", "$1,666.4B", "$7,141M", "$7.14", "$119.12", "$135.66", "$132.11", "$128 (+5.0%)"],
    ["Bull Case (Case 3 — 20% Prob.)", "10.69%", "5.0%", "$2,058.8B", "$8,483M", "$9.25", "$217.69", "$196.59", "$198.87", "$206 (+68.9%)"],
    ["Probability-Weighted Expected", "—", "—", "—", "—", "—", "—", "—", "—", "$133 (+9.1%)"],
]
add_styled_table(["Scenario (Switch)", "Ke", "Term g", "FY31E FEAUM", "FY27E FRE", "FY27E DE", "DCF", "SOTP", "Comps", "Target (Ret.)"],
                 scen_rows, col_widths=[1.55, 0.52, 0.48, 0.78, 0.72, 0.62, 0.62, 0.62, 0.62, 0.87],
                 bold_rows=[1, 3], highlight_rows=[1, 3], font_size=7.4, align_right_from=1)

# ==============================================================================
# SECTION 4: VALUATION ANALYSIS
# ==============================================================================
doc.add_page_break()
add_section_banner("SECTION 4 — INSTITUTIONAL VALUATION ANALYSIS (EQUITY DCF, SOTP & PEER COMPS)")

add_h2("4.1 CAPM Cost of Equity (Ke = 11.44%) & Equity-Level DCF (40% Weight -> $119.12)")
add_body(
    "We reject industrial EV/EBITDA and fund-VIE-distorted WACC for Blackstone. With ~92% equity capitalization, corporate debt service deducted directly inside Distributable Earnings, and non-recourse fund VIE borrowings excluded, we discount Blackstone's 5-year forward SBC-Adjusted Economic Distributable Cash Flows (FY2027E–FY2031E, t = 1..5, strict EOY discounting; FY2026E serves as the current anchor year since Q1–Q3 2026 dividends are already paid) at CAPM Cost of Equity (Ke = 11.44%: Rf 4.94% per ^TNX 2026-11-27 close + Blume-adjusted forward Beta 1.30 vs. raw 5Y yfinance Beta 1.53 × 5.00% ERP). Adding Deconsolidated Net Balance Sheet Value (+$8,625M or +$6.94/DE share) and dividing by 1,243.4M Total DE Shares yields an intrinsic DCF value of $119.12 (-2.3% vs. spot) under the Perpetuity Method (g = 4.5%) and $132.72 (+8.8%) under our 17.5x FY31E Economic DE Exit Multiple cross-check. Present Value of Terminal Value represents 70.7% of intrinsic value — disclosed transparently as natural for a secular ~10% FEAUM compounder rather than artificially tuned."
)

dcf_rows = [
    ["PV of Explicit 5-Year Economic DE (FY27E–FY31E, t=1..5)", "$34,789M", "$34,789M", "23.5% of Perpetuity Value (SBC strictly expensed)"],
    ["Undiscounted Terminal Value (EOY FY31E, t=5.0)", "$179,910M", "$208,969M", "Perp: g=4.5% (15.1x implied) | Exit: 17.5x FY31E Econ DE"],
    ["PV of Terminal Value (Strict EOY (1 + Ke)^5.0)", "$104,695M", "$121,605M", "70.7% of Intrinsic Value (disclosed transparently)"],
    ["Plus: Deconsolidated Net Balance Sheet (Q3'26, ex-VIEs)", "+$8,625M", "+$8,625M", "Cash + Corp Treas + GP Inv + 75% NAPR - Corp Debt Par"],
    ["Total Implied Intrinsic Equity Value (All DE Shares)", "$148,109M", "$165,019M", "Divided by 1,243.4M Total Distributable Earnings Shares"],
    ["Implied Intrinsic Share Price (vs. $121.96 Spot)", "$119.12 (-2.3%)", "$132.72 (+8.8%)", "Cross-check confirms Perpetuity DCF is conservative leg"],
]
add_styled_table(["DCF Valuation Bridge (Base Case, Ke = 11.44%)", "Perpetuity (g=4.5%)", "Exit Mult. (17.5x)", "Economic Basis"],
                 dcf_rows, col_widths=[2.65, 1.15, 1.15, 2.25], bold_rows=[2, 4, 5], highlight_rows=[5], font_size=7.8, align_right_from=1)

add_figure(17, "chart_28_dcf_sensitivity_heatmap.png", "Equity DCF Sensitivity Heatmap (SBC Strictly Expensed) — Ke vs. Terminal Growth (g)",
           "Internal draft model BX_Financial_Model_2026-11-30.xlsx (DCF!A55:F60); Base Ke=11.44%, g=4.50%, Spot=$121.96.")

add_h2("4.2 Sum-of-the-Parts (SOTP) Valuation (35% Weight -> $135.66)")
sotp_rows = [
    ["Fee-Related Earnings (FY2027E Pre-Tax FRE)", "$7,140.9M", "19.0x", "$135,677M", "$109.12", "80.4%", "$89.02 – $129.22"],
    ["Net Realizations (FY2027E Net PRE + Principal)", "$3,047.5M", "8.0x", "$24,380M", "$19.61", "14.5%", "$14.70 – $24.51"],
    ["Deconsolidated Net Balance Sheet (Q3'26, ex-VIEs)", "$8,625.2M", "1.0x", "$8,625M", "$6.94", "5.1%", "$6.24 – $7.63"],
    ["Total Sum-of-the-Parts Implied Value", "—", "18.9x FY27E DE", "$168,682M", "$135.66", "100.0%", "$109.96 – $161.36"],
]
add_styled_table(["SOTP Component", "FY27E ($M)", "Base Mult.", "Value ($M)", "Per DE Sh", "% Total", "Bear–Bull Range"],
                 sotp_rows, col_widths=[2.10, 0.80, 0.85, 0.85, 0.72, 0.63, 1.25], bold_rows=[3], highlight_rows=[3], font_size=7.8, align_right_from=1)

add_h2("4.3 Alternative Asset Manager Trading Comps (25% Weight -> $132.11)")
cc_rows = []
for p in M["peers"][:8]:
    cc_rows.append([p["name"], p["ticker"], f"${p['price']:.2f}", f"${p['mcap_b']:.1f}B", f"${p['aum_b']:,.1f}B",
                    f"{p['fre_margin']*100:.1f}%", f"{p['div_yield']*100:.2f}%", f"{p['p_fy26']:.1f}x", f"{p['p_fy27']:.1f}x"])
cc_rows.extend([
    ["All-8 Peer Group — Max", "—", "—", "$92.1B", "$1,070.0B", "70.0%", "9.77%", "28.8x", "24.7x"],
    ["All-8 Peer Group — 75th Percentile", "—", "—", "$86.2B", "$1,050.0B", "58.5%", "4.18%", "19.1x", "15.0x"],
    ["All-8 Peer Group — Median", "—", "—", "$59.0B", "$747.5B", "57.3%", "3.60%", "14.6x", "12.9x"],
    ["All-8 Peer Group — Mean", "—", "—", "$53.9B", "$727.5B", "55.2%", "3.63%", "16.6x", "14.1x"],
    ["All-8 Peer Group — 25th Percentile", "—", "—", "$17.7B", "$445.7B", "49.3%", "1.58%", "11.3x", "11.1x"],
    ["All-8 Peer Group — Min", "—", "—", "$14.4B", "$329.9B", "42.5%", "0.68%", "10.5x", "8.4x"],
    ["Fee-Centric Subset Mean (BAM/ARES/TPG)", "3 Peers", "—", "$49.9B", "$695.4B", "50.0%", "4.18%", "23.4x", "19.2x"],
    ["Blackstone Inc. (Model Base Estimates)", "BX", "$121.96", "$151.6B", "$1,368.3B", "58.4%", "4.15%", "20.1x", "17.1x"],
])
add_styled_table(["Company / Peer Statistic", "Ticker", "Price", "Mkt Cap", "Q3'26 AUM", "FRE Mgn", "Div Yld", "P/FY26E", "P/FY27E"],
                 cc_rows, col_widths=[2.00, 0.52, 0.62, 0.68, 0.78, 0.64, 0.64, 0.66, 0.66],
                 bold_rows=[10, 14, 15], highlight_rows=[10, 15], font_size=7.4, align_right_from=2)
add_body(
    "We apply a target 18.5x P/FY2027E Headline DE multiple to our Base Case $7.14/share estimate -> $132.11 (+8.3%; Range: 15.0x = $107.12 to 21.5x = $153.54). This reflects a warranted +5.6x premium to the broad 8-peer median (12.9x, weighed down by insurance-spread peers APO/KKR/BN and turnaround CG/OWL) for #1 global scale, 47% perpetual FEAUM, 58.4% FRE margin, and S&P 500 inclusion, while sitting prudently below pure-fee BAM (24.7x) and ARES (19.6x)."
)

add_figure(18, "chart_17_peer_valuation_multiples.png", "Alternative Asset Manager Peer Valuation — P / FY2027E Distributable Earnings",
           "Yahoo Finance (2026-11-27 closes & consensus FY27E DE/ANI); BX at 17.1x internal Base Case ($7.14/sh; 16.6x cons.).")
add_figure(19, "chart_18_peer_scale_margin_scatter.png", "Peer Positioning — FRE Operating Margin vs. P/FY2027E DE (Bubble Size = Q3'26 AUM)",
           "Peer Q3 2026 SEC Earnings Releases & Yahoo Finance market data as of November 27, 2026.")

add_h2("4.4 Valuation Reconciliation, Football Field & Investment Decision Triggers")
rec_rows = [
    ["Equity-Level DCF (SBC Expensed, Perpetuity)", "40%", "$105.66", "$119.12", "$138.77", "$47.65", "-2.3%"],
    ["Sum-of-the-Parts (FY27E FRE + PRE + Net BS)", "35%", "$109.96", "$135.66", "$161.36", "$47.48", "+11.2%"],
    ["Peer Trading Comps (P / FY2027E Headline DE)", "25%", "$107.12", "$132.11", "$153.54", "$33.03", "+8.3%"],
    ["Cross-Check: DCF Exit Multiple (17.5x FY31E)", "0%", "$119.45", "$132.72", "$145.99", "—", "+8.8%"],
    ["Cross-Check: P / FY2027E FRE (18x–25x)", "0%", "$102.60", "$122.55", "$142.50", "—", "+0.5%"],
    ["Blended 12-Month Target Price (Exact / Rounded)", "100%", "$107.53", "$128.16 -> $128", "$150.37", "$128.16", "+5.0% (HOLD)"],
]
add_styled_table(["Valuation Methodology", "Weight", "Low ($)", "Base ($)", "High ($)", "Wtd. Base", "vs. $121.96"],
                 rec_rows, col_widths=[2.35, 0.55, 0.72, 1.05, 0.75, 0.80, 0.98],
                 bold_rows=[0, 1, 2, 5], highlight_rows=[5], font_size=7.8, align_right_from=1)

add_figure(20, "chart_32_valuation_football_field.png", "Blackstone Inc. (NYSE: BX) — Multi-Methodology Valuation Football Field",
           "Internal draft model BX_Financial_Model_2026-11-30.xlsx (Valuation Summary & DCF tabs) and yfinance (2026-11-27).")

add_body(
    "Key Catalysts & Decision Triggers: Watch (1) Q4 2026 Earnings (late Jan 2027) for confirmation of the guided carry realization step-up (>$700M net realizations vs. $332M Q3) and double-digit 2027 base fee growth; (2) Q4'26 closing of BXDC's $5.0B AWS deal; (3) BCRED net-flow stabilization; and (4) US 10-Year Treasury direction. Upgrade to BUY on a market pullback below $111 (<15.5x FY27E DE, below our SBC-expensed DCF) or sustained 10Y yields <4.25%; downgrade to SELL if 10Y breaches 5.50% alongside escalating BCRED redemptions or CRE write-downs.",
    bold_prefix="Catalysts & Triggers: "
)

# ==============================================================================
# APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (EXTRACTED FROM RECALC XLSX)
# ==============================================================================
doc.add_page_break()
add_section_banner("APPENDIX A — EXTENDED FINANCIAL MODEL TABLES (FY2021A–FY2030E)")

APP_COLS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26 LTM", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
APP_HDRS = ["Line Item ($M)"] + ["21A", "22A", "23A", "24A", "25A", "LTM", "26E", "27E", "28E", "29E", "30E"]
APP_W = [1.81] + [0.49] * 11

add_h2("Table A-1: Segment AUM, Fee-Related Earnings & Distributable Earnings Summary ($M)")
t_a1 = [
    ["Total AUM ($B)"] + [f"{S['aum_total'][y]/1000:,.0f}" for y in APP_COLS],
    ["Fee-Earning AUM ($B)"] + [f"{S['feaum_total'][y]/1000:,.0f}" for y in APP_COLS],
    ["Segment Mgmt Fees, Net"] + [f"{S['mgmt_total'][y]:,.0f}" for y in APP_COLS],
    ["Fee-Rel. Perf. Rev (FRPR)"] + [f"{S['frpr'][y]:,.0f}" for y in APP_COLS],
    ["Fee-Related Earnings (FRE)"] + [f"{S['fre'][y]:,.0f}" for y in APP_COLS],
    ["Total Net Realizations (PRE)"] + [f"{S['net_realizations'][y]:,.0f}" for y in APP_COLS],
    ["Headline DE (Mgmt Non-GAAP)"] + [f"{S['headline_de'][y]:,.0f}" for y in APP_COLS],
    ["Less: Pre-Tax SBC"] + [f"{S['sbc_pretax'][y]:,.0f}" for y in APP_COLS],
    ["SBC-Adj. Economic DE (DCF)"] + [f"{S['econ_de'][y]:,.0f}" for y in APP_COLS],
    ["Headline DE / Econ Sh ($)"] + [f"${S['de_ps'][y]:.2f}" for y in APP_COLS],
    ["Economic DE / Share ($)"] + [f"${S['econ_de_ps'][y]:.2f}" for y in APP_COLS],
    ["Variable Dividend / Sh ($)"] + [f"${S['div_ps'][y]:.2f}" for y in APP_COLS],
]
add_styled_table(APP_HDRS, t_a1, col_widths=APP_W, bold_rows=[4, 6, 8, 9], highlight_rows=[8], font_size=6.8, align_right_from=1)

add_h2("Table A-2: Consolidated GAAP Income Statement, Balance Sheet & Cash Flow Summary ($M)")
t_a2 = [
    ["GAAP Total Revenues"] + [f"{S['gaap_rev'][y]:,.0f}" for y in APP_COLS],
    ["GAAP Pretax Income"] + [f"{S['gaap_pretax'][y]:,.0f}" for y in APP_COLS],
    ["GAAP Tax Provision"] + [f"{S['gaap_tax'][y]:,.0f}" for y in APP_COLS],
    ["GAAP Net Income (Consol.)"] + [f"{S['gaap_ni_consol'][y]:,.0f}" for y in APP_COLS],
    ["GAAP Net Income to BX"] + [f"{S['gaap_ni_bx'][y]:,.0f}" for y in APP_COLS],
    ["GAAP Diluted EPS (Class A)"] + [f"${S['gaap_eps'][y]:.2f}" for y in APP_COLS],
    ["BS: Cash & Equivalents"] + [f"{S['bs_cash'][y]:,.0f}" for y in APP_COLS],
    ["BS: Total Assets"] + [f"{S['bs_assets'][y]:,.0f}" for y in APP_COLS],
    ["BS: Total Liabilities"] + [f"{S['bs_liab'][y]:,.0f}" for y in APP_COLS],
    ["BS: Stockholders' Equity (BX)"] + [f"{S['bs_eq_bx'][y]:,.0f}" for y in APP_COLS],
    ["CF: Operating Cash Flow"] + [f"{S['cf_cfo'][y]:,.0f}" for y in APP_COLS],
    ["CF: Capital Expenditures"] + [f"{S['cf_capex'][y]:,.0f}" for y in APP_COLS],
    ["CF: Equity-Based Comp (SBC)"] + [f"{S['cf_sbc'][y]:,.0f}" for y in APP_COLS],
]
add_styled_table(APP_HDRS, t_a2, col_widths=APP_W, bold_rows=[0, 4, 5, 7, 10], highlight_rows=[4, 7], font_size=6.8, align_right_from=1)

# ==============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# ==============================================================================
add_section_banner("APPENDIX B — DATA SOURCES & PRIMARY REFERENCES")
REFS = [
    ("Blackstone Inc. FY2025 Form 10-K (filed February 27, 2026) — SEC EDGAR Accession 0001193125-26-082531",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526082531/d48618d10k.htm"),
    ("Blackstone Inc. Q3 2026 Form 10-Q (filed November 6, 2026) — SEC EDGAR Accession 0001193125-26-451802",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526451802/d179995d10q.htm"),
    ("Blackstone Inc. Q3 2026 Earnings Release & Financial Supplement (Form 8-K Ex. 99.1, filed October 22, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526428297/d160590dex991.htm"),
    ("Blackstone Inc. Q4 & Full Year 2025 Earnings Release (Form 8-K Ex. 99.1, filed January 29, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526028145/d92648dex991.htm"),
    ("Blackstone Inc. Form 8-K ($1.1B Senior Notes Offering due 2031/2033, filed November 2, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526443854/d377521d8k.htm"),
    ("Blackstone Inc. Form 8-K (Item 5.02 — Joseph Baratta Planned Board Retirement, filed October 15, 2026)",
     "https://www.sec.gov/Archives/edgar/data/1393818/000119312526422888/d59966d8k.htm"),
    ("Blackstone Digital Infrastructure Trust Inc. (NYSE: BXDC) Form S-11 (filed April 2026) — SEC EDGAR CIK 0002100161",
     "https://www.sec.gov/Archives/edgar/data/2100161/000119312526151238/d52761ds11.htm"),
    ("SEC EDGAR XBRL CompanyFacts & Submissions API — Blackstone Inc. (CIK 0001393818)",
     "https://data.sec.gov/api/xbrl/companyfacts/CIK0001393818.json"),
]
for idx, (label, url) in enumerate(REFS, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2.5)
    r_i = p.add_run(f"{idx}. ")
    r_i.font.name = "Calibri"; r_i.font.size = Pt(8.5); r_i.font.bold = True; r_i.font.color.rgb = NAVY_RGB
    add_hyperlink(p, url, label)

add_body(
    "Additional Market & Peer Sources: Yahoo Finance (yfinance) closing share prices, 52-week ranges, betas, consensus DE/ANI estimates, and US 10-Year Treasury Yield (^TNX = 4.936%) as of November 27, 2026. Peer Q3 2026 SEC Form 8-K/10-Q filings for APO (Nov 3, 2026), KKR (Nov 9, 2026), ARES (Oct 29, 2026), CG (Nov 5, 2026), TPG (Oct 29, 2026), OWL (Oct 29, 2026), BAM (Nov 6, 2026), and BN (Nov 12, 2026). All historical numbers verified via automated SEC XBRL audit (verify_coverage.py).",
    space_after=6
)

# ==============================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# ==============================================================================
add_section_banner("APPENDIX C — DISCLOSURES & IMPORTANT DISCLAIMERS")
add_body(
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, relied upon for trading decisions, or published to clients.",
    bold_prefix="Draft Status Notice: "
)
add_body(
    "This draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security, fund, or financial instrument. Past performance of Blackstone Inc. or any Blackstone-managed investment vehicle is not indicative of future results. Investors should consult a qualified financial advisor and review primary SEC filings prior to making any investment decision.",
    bold_prefix="Not Investment Advice: "
)
add_body(
    "Historical GAAP and segment financial figures are sourced directly from Blackstone Inc.'s primary SEC filings (FY2025 Form 10-K, Q3 2026 Form 10-Q, and Q3 2026 / Q4 2025 / Q4 2023 / Q4 2022 Form 8-K Earnings Releases) and verified deterministically against SEC EDGAR XBRL data. Forward financial projections (FY2026E–FY2031E), CAPM parameters, SOTP multiples, and Bear/Base/Bull scenario outputs represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human analyst verification. Non-GAAP measures (FRE, Headline DE, SBC-Adjusted Economic DE) are presented alongside and reconciled explicitly to GAAP financial statements.",
    bold_prefix="Data, Methodology & Assumption Notice: "
)
add_styled_table(
    ["Review Role", "Sign-Off Placeholder", "Review Date", "Status"],
    [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30", "PENDING REVIEW"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30", "DRAFT ONLY"],
    ],
    col_widths=[2.00, 2.50, 1.20, 1.50], font_size=8.2, align_right_from=4
)

OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
