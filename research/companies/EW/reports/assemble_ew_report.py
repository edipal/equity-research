#!/usr/bin/env python3
"""
Edwards Lifesciences Corporation (NYSE: EW)
Task 5: Institutional Initiation of Coverage Report Assembler (.docx)
Reads cached values from LibreOffice-recalculated EW_Financial_Model_2026-11-28.xlsx,
embeds Task 1 prose verbatim (converted cleanly to Word styles), integrates Task 3 valuation
and all 16 Task 4 300-DPI PNG charts (<= 6.0" width), and appends Data Sources (hyperlinked)
and mandatory Disclosures & Important Disclaimers.
"""

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO = Path("/home/antigravity/edipal/equity-research")
EW_DIR = REPO / "research/companies/EW"
MODEL_PATH = EW_DIR / "models/EW_Financial_Model_2026-11-28.xlsx"
RES_MD = EW_DIR / "reports/EW_Research_Document_2026-11-28.md"
VAL_MD = EW_DIR / "reports/EW_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = EW_DIR / "reports/charts"
OUT_DOCX = EW_DIR / "reports/EW_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_SUB = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_TOT = "BDD7EE"
HEX_RED = "C00000"
HEX_WARN = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Load recalculated workbook (data_only=True)
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

# Verify cached values exist!
assert ws_val["B13"].value is not None, "Workbook is uncached! Run recalc_xlsx.py --in-place first."

doc = Document()

# Page setup: Letter, 0.75" margins -> 7.0" usable width (charts capped <= 6.0")
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = False

# Base typography: Calibri (Carlito metric-compatible in Linux LibreOffice)
normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(9.5)
normal_style.font.color.rgb = RGB_DARK
normal_style.paragraph_format.space_after = Pt(4)
normal_style.paragraph_format.line_spacing = 1.12

for lvl, sz, clr in [(1, 14, RGB_NAVY), (2, 11.5, RGB_BLUE), (3, 10.5, RGB_NAVY)]:
    st = doc.styles[f"Heading {lvl}"]
    st.font.name = "Calibri"
    st.font.size = Pt(sz)
    st.font.bold = True
    st.font.color.rgb = clr
    st.paragraph_format.space_before = Pt(10 if lvl == 1 else 7)
    st.paragraph_format.space_after = Pt(4)
    st.paragraph_format.keep_with_next = True

# ---------------------------------------------------------------------------
# XML Helpers
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_field(run, field_instruction):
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

def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "17")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(color); r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_formatted_runs(p, text, base_size=9.5, base_color=RGB_DARK):
    """Parse **bold**, *italic*, `code` markdown tokens cleanly so ZERO raw tokens remain."""
    text = text.replace("`", "")
    # Split on **bold** first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+?\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp)
                    r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color

def add_styled_table(headers, rows, col_widths=None, bold_rows=None, right_align_from=1, font_size=8.2):
    bold_rows = set(bold_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    # Header row
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE
    # Data rows
    for i, row in enumerate(rows):
        is_bold = i in bold_rows
        bg = HEX_TOT if is_bold else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        tr = tbl.rows[i + 1]._tr
        tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(row):
            cell = tbl.rows[i + 1].cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 32, 32, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0); p.paragraph_format.space_before = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            txt = str(val).replace("**", "").replace("*", "")
            r = p.add_run(txt)
            r.bold = is_bold or (j == 0 and is_bold)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK
    if col_widths:
        for row_obj in tbl.rows:
            for j, w_in in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w_in)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(3); p_sp.paragraph_format.space_before = Pt(0)
    return tbl

def add_chart(fname, caption, source, width_in=5.9):
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6); p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True; rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.color.rgb = RGB_NAVY
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_after = Pt(1); p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))
    p_src = doc.add_paragraph()
    p_src.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8); rs.font.color.rgb = RGB_GREY

def add_callout_box(title, body_text, bg_hex=HEX_SUB, border_hex=HEX_NAVY):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.rows[0].cells[0]
    cell.width = Inches(7.0)
    set_cell_bg(cell, bg_hex)
    set_cell_margins(cell, 70, 70, 110, 110)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "\n")
    rt.bold = True; rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, body_text, base_size=9.0)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)

# Configure Running Header & Footer (Mandatory Draft Banner + Page X of Y)
hdr = doc.sections[0].header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("EDWARDS LIFESCIENCES CORPORATION (NYSE: EW)  |  INITIATING COVERAGE  |  DRAFT — INTERNAL ANALYST REVIEW ONLY")
hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = RGB_GREY

ftr = doc.sections[0].footer
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = RGB_RED; fr1.bold = True
r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_GREY
add_field(r_pg, "PAGE")
fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = RGB_GREY
r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.5); r_np.font.color.rgb = RGB_GREY
add_field(r_np, "NUMPAGES")

# Format helpers for Excel values
def f_curr(v, dec=1):
    if v is None: return "—"
    return f"${v:,.{dec}f}" if v >= 0 else f"(${abs(v):,.{dec}f})"
def f_pct(v, dec=1):
    if v is None: return "—"
    return f"{v*100:.{dec}f}%"
def f_px(v):
    if v is None: return "—"
    return f"${v:,.2f}"
def f_mult(v):
    if v is None or isinstance(v, str): return str(v or "NM")
    return f"{v:.1f}x"

# ===========================================================================
# PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE SNAPSHOT
# ===========================================================================
# Top Draft Warning Banner
t_warn = doc.add_table(rows=1, cols=1)
t_warn.alignment = WD_TABLE_ALIGNMENT.CENTER
cw = t_warn.rows[0].cells[0]; cw.width = Inches(7.0)
set_cell_bg(cw, HEX_WARN); set_cell_margins(cw, 40, 40, 80, 80)
pw = cw.paragraphs[0]; pw.alignment = WD_ALIGN_PARAGRAPH.CENTER; pw.paragraph_format.space_after = Pt(0)
rw = pw.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rw.bold = True; rw.font.name = "Calibri"; rw.font.size = Pt(9); rw.font.color.rgb = RGB_RED

# Main Navy Masthead
t_head = doc.add_table(rows=1, cols=2)
t_head.alignment = WD_TABLE_ALIGNMENT.CENTER
c_l, c_r = t_head.rows[0].cells
c_l.width = Inches(4.7); c_r.width = Inches(2.3)
set_cell_bg(c_l, HEX_NAVY); set_cell_bg(c_r, HEX_NAVY)
set_cell_margins(c_l, 80, 80, 100, 80); set_cell_margins(c_r, 80, 80, 80, 100)
pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(1)
r_ic = pl.add_run("INITIATING COVERAGE  |  HEALTHCARE — STRUCTURAL HEART MEDTECH\n")
r_ic.bold = True; r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_co = pl.add_run("Edwards Lifesciences Corporation (NYSE: EW)\n")
r_co.bold = True; r_co.font.name = "Calibri"; r_co.font.size = Pt(16); r_co.font.color.rgb = RGB_WHITE
r_sub = pl.add_run("Pure-Play Structural Heart Leader Entering Multi-Year Clinical Wave, But Valuation Reflects Near-Perfection")
r_sub.italic = True; r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(1)
r_rat = pr.add_run(f"RATING: {ws_val['H13'].value}\n")
r_rat.bold = True; r_rat.font.name = "Calibri"; r_rat.font.size = Pt(15); r_rat.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
r_tp = pr.add_run(f"12M Target Price: {f_px(ws_val['B13'].value)}\n")
r_tp.bold = True; r_tp.font.name = "Calibri"; r_tp.font.size = Pt(11); r_tp.font.color.rgb = RGB_WHITE
r_cp = pr.add_run(f"Current Price: {f_px(ws_val['D13'].value)} (2026-11-27)\nImplied Return: {ws_val['F13'].value*100:+.1f}%")
r_cp.font.name = "Calibri"; r_cp.font.size = Pt(8.8); r_cp.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

# Metadata Strip (Analyst + Key Market Stats)
t_meta = doc.add_table(rows=2, cols=4)
t_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(t_meta)
meta_cells = [
    [("Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"), ("Report Date:", "November 28, 2026"),
     ("Market Cap (Dil.):", f"${ws_dcf['C10'].value/1000:.2f}B"), ("Enterprise Value:", f"${ws_dcf['C17'].value/1000:.2f}B")],
    [("52-Week Range:", "$74.66 – $108.00"), ("Cash & ST Inv.:", f"${ws_dcf['C14'].value/1000:.2f}B (Net Cash $4.05B)"),
     ("FY27E P/E / EV/EBITDA:", f"{ws_comp['O20'].value:.1f}x / {ws_dcf['C17'].value/ws_is['H20'].value:.1f}x"), ("Dividend Yield:", "0.0% ($1.3B Buyback Auth)")],
]
for ri, mrow in enumerate(meta_cells):
    for ci, (k, v) in enumerate(mrow):
        c = t_meta.rows[ri].cells[ci]
        set_cell_bg(c, HEX_ZEBRA if ri == 0 else "FFFFFF")
        set_cell_margins(c, 30, 30, 50, 50)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        rk = p.add_run(k + " "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.font.color.rgb = RGB_NAVY
        rv = p.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.font.color.rgb = RGB_DARK

# Page 1 Investment Highlights (4 quantified ■ bullets)
p_ih = doc.add_paragraph()
p_ih.paragraph_format.space_before = Pt(5); p_ih.paragraph_format.space_after = Pt(2)
rih = p_ih.add_run("INVESTMENT SUMMARY — INITIATING AT HOLD WITH $97.00 TARGET PRICE (-8.5%)")
rih.bold = True; rih.font.name = "Calibri"; rih.font.size = Pt(9.5); rih.font.color.rgb = RGB_NAVY

bullets_p1 = [
    ("■ Wide-Moat Structural Heart Leader Entering a Multi-Year Clinical Wave: ",
     "Following the $4.2B Critical Care sale (Sept 2024), Edwards is a pure-play structural heart powerhouse with 78.0% GAAP gross margins, ~60%–65% global TAVR share, and a landmark 2025–2026 clinical/regulatory sweep: EARLY TAVR FDA approval (May 2025), SAPIEN M3 TMVR approval (Dec 2025), finalized CMS TAVR NCD (Sept 2026), PASCAL Tricuspid approval (Oct 2026), and superior PROGRESS moderate-AS NEJM data (Nov 2026)."),
    ("■ Durable ~10% Revenue Compounding & 50–100 bps Annual Margin Expansion: ",
     "Q3 2026 sales rose 11.2% CC to $1.72B (TAVR +8.8% CC, TMTT +45.6% CC), driving a full-year guidance raise to ~11.5% growth and $2.97–$3.05 Adjusted EPS. We model FY2026E–FY2031E Base revenue CAGR of 9.7% ($6.80B to $10.81B), TMTT reaching $1.95B by 2030 ($2.27B by 2031), and GAAP EBIT margin expanding from 29.5% (FY27E) to 33.3% (FY31E) with SBC fully expensed."),
    ("■ Valuation Discipline at a 4.94% 10-Year Treasury Yield Drives HOLD Rating: ",
     "After rallying +21% since mid-October to $106.00 ahead of the Dec 4 Investor Conference, EW trades at 31.0x FY27E Adjusted EPS ($3.42) and 28.1x LTM Adjusted EBITDA vs. broad MedTech medians of 15.4x / 13.9x. At a 9.05% gross-cap WACC, our 50/50 blended DCF ($77.89 Perpetuity / $113.88 Exit Multiple) and Quality-Adjusted Comps ($98.85 EV/EBITDA / $99.18 NTM P/E) yield a $97.00 Target Price (-8.5%), aligned with our $96.81 probability-weighted Bear/Base/Bull EV."),
    ("■ Key Catalysts & Watchlist Entry Discipline: ",
     "Near-term focus centers on the Dec 4, 2026 Investor Conference (initial FY27 guidance & PROGRESS FDA timeline), 2027 CMS NCD site rollout, and PASCAL TR / SAPIEN M3 commercialization—balanced against hospital cath-lab bottlenecks, Section 232 tariff risk, Oct 2026 Commander M delivery alerts, and $383.8M in 9M26 VIE/IPR&D impairments. Pullbacks toward $80–$85 (below watchlist entry $88) would offer an attractive Buy entry."),
]
for b_lead, b_txt in bullets_p1:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(1.8); p.paragraph_format.line_spacing = 1.03
    r1 = p.add_run(b_lead); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(7.9); r1.font.color.rgb = RGB_NAVY
    r2 = p.add_run(b_txt); r2.font.name = "Calibri"; r2.font.size = Pt(7.9); r2.font.color.rgb = RGB_DARK

# Page 1 Figure 1 Stock Chart (compact 3.25" so masthead + 4 bullets + Figure 1 + full 8-row Summary Table fit cleanly on Page 1!)
add_chart("chart_01_stock_price_performance.png",
          "Figure 1 — Edwards Lifesciences (NYSE: EW) 24-Month Share Price, SMAs & Clinical Catalysts",
          "NYSE / yfinance through 2026-11-27; SEC filings & Edwards press releases.", width_in=3.25)

# Page 1 Financial Summary Table (FY2023A-FY2028E)
p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
p1_hdrs = ["Financial Summary ($M, Cont. Ops)"] + [ws_is.cell(5, c).value for c in p1_cols]
p1_rows = [
    ["Net Sales ($M)"] + [f_curr(ws_is.cell(6, c).value, 1) for c in p1_cols],
    ["YoY Revenue Growth (%)"] + [f_pct(ws_is.cell(7, c).value, 1) for c in p1_cols],
    ["GAAP Gross Margin (%)"] + [f_pct(ws_is.cell(10, c).value, 1) for c in p1_cols],
    ["GAAP Operating Margin (%)"] + [f_pct(ws_is.cell(18, c).value, 1) for c in p1_cols],
    ["Adjusted Operating Margin (Non-GAAP)"] + [f_pct(ws_is.cell(42, c).value, 1) for c in p1_cols],
    ["GAAP Diluted EPS (Cont. Ops, $)"] + [f_px(ws_is.cell(36, c).value) for c in p1_cols],
    ["Adjusted Diluted EPS (Non-GAAP, $)"] + [f_px(ws_is.cell(43, c).value) for c in p1_cols],
    ["Levered Free Cash Flow ($M)"] + [f_curr(ws_cf.cell(18, c_cf).value, 1) for c_cf in [2, 3, 4, 6, 7, 8]],
]
add_styled_table(p1_hdrs, p1_rows, col_widths=[2.32] + [0.78]*6, bold_rows=[0, 6, 7], font_size=7.4)

# ===========================================================================
# PAGE 2: TABLE OF CONTENTS
# ===========================================================================
doc.add_page_break()
doc.add_heading("Table of Contents", level=1)
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

toc_outline = [
    ["Cover / Page 1", "Initiating Coverage Executive Snapshot, Rating Box, Figure 1 & Financial Summary"],
    ["Section 1", "Investment Thesis, Catalysts & Risk Balance (Four Pillars & Upcoming Catalysts)"],
    ["Section 2", "Company 101: Overview, History, Management & Governance, Products, GTM, Industry, Competition, TAM & 12 Categorized Risks"],
    ["Section 3", "Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios (IS, Revenue Model, CF & Capital Allocation)"],
    ["Section 4", "Valuation Analysis: Gross-Cap WACC (9.05%), Mid-Year DCF, 5×5 Sensitivities, 7-Peer Comps & Valuation Football Field"],
    ["Appendix A", "Consolidated Balance Sheet Schedule (FY2023A–FY2031E, Balance Check = $0.00)"],
    ["Appendix B", "Data Sources & References (Primary SEC Filings, Releases & Market Data Hyperlinks)"],
    ["Appendix C", "Disclosures & Important Disclaimers (Draft Status & Review Sign-Off Block)"],
]
add_styled_table(["Report Section", "Coverage Scope & Key Exhibits"], toc_outline, col_widths=[1.45, 5.55], right_align_from=99, font_size=8.6)

p_toc_note = doc.add_paragraph()
p_toc_note.paragraph_format.space_before = Pt(4)
rtn = p_toc_note.add_run("Note: Dynamic Word TOC page numbers refresh automatically upon Microsoft Word 'Update Field'. Sections integrate primary SEC filings (FY2025 10-K, Q3 2026 10-Q, 2026 DEF 14A, 2026 8-Ks), our audited 9-tab financial model, and 21 publication-grade 300 DPI charts.")
rtn.italic = True; rtn.font.name = "Calibri"; rtn.font.size = Pt(8.5); rtn.font.color.rgb = RGB_GREY

# ===========================================================================
# SECTION 1: INVESTMENT THESIS, CATALYSTS & KEY RISKS
# ===========================================================================
doc.add_page_break()
doc.add_heading("1. Investment Thesis, Catalysts & Risk Balance", level=1)

add_callout_box(
    "Initiation Verdict: HOLD | 12-Month Target Price: $97.00 (-8.5%) | Watchlist Entry Watch: $80.00–$88.00",
    "Edwards Lifesciences combines a **5.0/5 wide clinical moat** with a newly energized multi-year growth runway across asymptomatic severe AS (EARLY TAVR + finalized September 2026 CMS NCD), moderate AS (superior PROGRESS trial data at TCT 2026), and a complete TMTT repair-and-replacement portfolio (PASCAL TR, EVOQUE, SAPIEN M3). However, at **$106.00/share** (31.0x FY27E Adjusted EPS, 28.1x LTM Adjusted EBITDA) against a **4.94% 10-year Treasury yield** (9.05% WACC), the market prices in flawless execution. We initiate at **HOLD** ($97.00 target), preserving discipline for more attractive entry points."
)

doc.add_heading("1.1 Four Core Pillars of the Investment Case", level=2)
pillars = [
    ("Pillar 1 — Pure-Play Structural Heart Focus & Unmatched Clinical Evidence Moat",
     "The September 2024 divestiture of Critical Care to BD ($4.2B) transformed Edwards into a focused structural heart innovator reinvesting ~16.5% of sales into R&D (nearly double diversified peers MDT and ABT). Across more than 15 years of randomized PARTNER trials, EARLY TAVR (901 patients), PROGRESS (744 patients, NEJM Nov 2026), TRISCEND II, ENCIRCLE, and CLASP II TR, Edwards has built a regulatory and clinical evidence moat that competitors cannot replicate quickly—underscored by Boston Scientific's May 2025 exit from European/OUS TAVR."),
    ("Pillar 2 — TAVR Re-Acceleration Shifts from Share Gains to Secular Volume Expansion",
     "Following mid-2024 hospital cath-lab capacity headwinds, TAVR re-accelerated to +9.3% in FY2025 ($4.49B) and +11.1% reported (+10.1% CC) in 9M 2026 ($3.70B), prompting management to raise FY2026 TAVR guidance to 9.0%–9.5% CC. While four quarters of share gains post-BSX exit have now annualized, the May 2025 EARLY TAVR asymptomatic FDA label, the finalized September 10, 2026 CMS TAVR NCD (expanding asymptomatic coverage, heart-team flexibility, and site eligibility), and the positive PROGRESS moderate-AS readout underpin our Base Case 7.9% FY26E–FY31E TAVR CAGR [ASSUMPTION]."),
    ("Pillar 3 — TMTT Delivers a True Second Multi-Billion-Dollar Growth Engine",
     "Unlike Abbott (anchored in TEER clips) or Medtronic (lacking commercial TMTT scale), Edwards now offers physicians a complete U.S. and European toolbox spanning mitral/tricuspid repair (PASCAL Precision & Capture Clarity, FDA-approved for TR in October 2026) and complete valve replacement (EVOQUE TTVR incl. transjugular access; SAPIEN M3 transseptal TMVR approved Dec 2025, RESILIA launched in Europe Q3 2026). TMTT grew 47.7% YoY in 9M 2026 ($583.2M), tracking toward FY26E guidance of $780M–$790M ex-IHFM and $1.95B in FY2030E (vs. management's $2.0B target) [ASSUMPTION]."),
    ("Pillar 4 — Operating Leverage, Fortress Balance Sheet & Disciplined Valuation Realism",
     "With FY2026E Adjusted Operating Margin guided to the high end of 28%–29% (+150 bps CC) and CFO Doretta Mistras targeting 50–100 bps of annual underlying expansion thereafter, we project GAAP EBIT margin reaching 33.3% by FY2031E (with SBC fully expensed) and Levered FCF compounding from $1.58B (FY26E) to $3.31B (FY31E). Supported by $4.64B in cash/ST investments vs. $598.8M debt and $1.3B in remaining buyback authorization, downside is well cushioned—yet our 9.05% WACC DCF ($77.89 Perpetuity / $113.88 Exit Multiple) and quality-adjusted comps ($99) demonstrate limited 12-month upside from $106.00."),
]
for pt_title, pt_body in pillars:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r1 = p.add_run(pt_title + ": "); r1.bold = True; r1.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, pt_body)

doc.add_heading("1.2 Key Upcoming Catalysts & Balanced Risk Matrix", level=2)
cat_rows = [
    ["Dec 4, 2026", "Annual Investor Conference (NYSE)", "High", "Initial FY2027 revenue/EPS guidance, PROGRESS moderate-AS FDA filing timeline, CMS NCD ramp cadence."],
    ["Q1–Q2 2027", "PASCAL Precision TR & SAPIEN M3 U.S. Ramp", "High", "First full commercial quarters post-Oct 2026 TR approval; resolution of Oct 2026 Commander M lot alert."],
    ["FY2027", "CMS TAVR NCD Hospital Implementation", "Medium-High", "New site openings under updated volume rules and progressive asymptomatic severe AS referral activation."],
    ["2H 2027–2028", "FDA Review of Moderate AS (PROGRESS)", "High", "Potential label expansion into moderate AS with at-risk features (~2x severe AS prevalence per ACTIVATE)."],
    ["2027–2028", "Valencia, Spain Valve Plant & RESILIA TMTT", "Medium", "European supply-chain capacity expansion and RESILIA tissue rollout across EVOQUE/SAPIEN M3."],
]
add_styled_table(["Target Timing", "Catalyst / Milestone", "Impact", "Analytical Significance"], cat_rows,
                 col_widths=[1.05, 1.95, 0.85, 3.15], right_align_from=99, font_size=8.2)

# ===========================================================================
# SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE CONVERTED CLEANLY + INLINE CHARTS)
# ===========================================================================
doc.add_page_break()
doc.add_heading("2. Company 101: Business, Management, Industry & Competitive Deep Dive", level=1)

# Parse Task 1 markdown cleanly into Word elements, injecting charts at natural section breaks!
res_lines = RES_MD.read_text(encoding="utf-8").splitlines()
in_toc = False
in_sources = False
table_buf = []
section_chart_triggers = {
    "## 4. Products & Services": ("chart_35_portfolio_mix_evolution.png", "Figure 35 — Revenue Mix Diversification: TMTT Rising from 2.6% (FY22A) to 21.0% (FY31E)", "FY24/25 10-K, Q3 2026 10-Q; Base Case Model [ASSUMPTION]."),
    "## 5. Customers & Go-to-Market Strategy": ("chart_05_tmtt_growth_trajectory.png", "Figure 5 — TMTT Growth Engine Scaling Toward Management's $2.0B 2030 Target", "FY24/25 10-K, Q3 2026 Earnings Call; Base Case Model [ASSUMPTION]."),
    "## 9. Risk Assessment": ("chart_15_structural_heart_tam.png", "Figure 15 — Global Structural Heart Addressable Market Expansion (2026E vs. 2030E)", "Analyst TAM Estimates [ASSUMPTION] informed by Edwards Investor Day, ACTIVATE & PROGRESS."),
}

def flush_md_table(buf):
    if not buf:
        return
    parsed = []
    for line in buf:
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        # Skip separator row like |---|---:|
        if all(re.match(r"^:?-+:?$", c.replace(" ", "")) for c in cells if c):
            continue
        parsed.append(cells)
    if len(parsed) >= 2:
        hdrs = parsed[0]
        data_rows = parsed[1:]
        w_each = 7.0 / len(hdrs)
        widths = [w_each * 1.45] + [(7.0 - w_each * 1.45) / max(1, len(hdrs) - 1)] * (len(hdrs) - 1) if len(hdrs) > 2 else [3.5, 3.5]
        add_styled_table(hdrs, data_rows, col_widths=widths, right_align_from=99 if len(hdrs) <= 5 and not any("$" in x for x in data_rows[0][1:]) else 1, font_size=8.0)

for line in res_lines:
    s = line.strip()
    # Skip top blockquote banner, TOC, horizontal rules, and Data Sources (put Sources in Appendix B!)
    if s.startswith(">") or s == "---":
        continue
    if s == "## Table of Contents":
        in_toc = True; continue
    if s.startswith("## 1. Company Overview"):
        in_toc = False
    if in_toc:
        continue
    if s.startswith("## 10. Data Sources"):
        flush_md_table(table_buf); table_buf = []
        in_sources = True; break

    # Handle markdown tables
    if s.startswith("|") and s.endswith("|"):
        table_buf.append(s)
        continue
    elif table_buf:
        flush_md_table(table_buf); table_buf = []

    if not s:
        continue

    # Check if we should insert an inline chart right BEFORE the next major heading
    if s in section_chart_triggers:
        fn, cap, src = section_chart_triggers[s]
        add_chart(fn, cap, src, width_in=5.8)

    if s.startswith("## "):
        # Convert "## 1. Company Overview" -> Heading 2 "2.1 Company Overview"
        m = re.match(r"^##\s+(\d+)\.\s+(.*)$", s)
        title_txt = f"2.{m.group(1)} {m.group(2)}" if m else s[3:]
        doc.add_heading(title_txt, level=2)
        if m and m.group(1) == "3":
            # After governance section later we'll add ownership chart
            pass
    elif s.startswith("### "):
        doc.add_heading(s[4:], level=3)
    elif s.startswith("- ") or re.match(r"^\d+\.\s+", s):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.space_after = Pt(2.5)
        bullet_txt = ("• " + s[2:]) if s.startswith("- ") else s
        add_formatted_runs(p, bullet_txt, base_size=9.2)
    else:
        p = doc.add_paragraph()
        add_formatted_runs(p, s, base_size=9.3)

flush_md_table(table_buf); table_buf = []
add_chart("chart_34_ownership_and_capitalization.png",
          "Figure 34 — Institutional Ownership Concentration (2026 DEF 14A) & Gross Capitalization Structure",
          "2026 DEF 14A (filed 2026-03-26), Q3 2026 10-Q & EW_Financial_Model (WACC tab).", width_in=5.8)

# ===========================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING
# ===========================================================================
doc.add_page_break()
doc.add_heading("3. Financial Analysis, Projection Assumptions & Scenarios", level=1)

doc.add_heading("3.1 Historical Continuing Operations Performance (FY2022A–9M 2026A)", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "All historical financial statements in this report strictly reflect **Continuing Operations** (excluding the Critical Care product group divested to BD on September 3, 2024 for $4.2B, which generated $2,773.7M in discontinued-operations net income in FY2024). Continuing-operations revenue compounded at a **10.8% CAGR** from $4,464.0M in FY2022A to $6,067.6M in FY2025A (+11.5% YoY), accelerating further to **$5,105.1M in 9M 2026A (+13.5% reported, +12.2% CC)** and **$6,674.7M on an LTM Q3 2026 basis** (FY2025 Form 10-K; Q3 2026 Form 10-Q)."
)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Crucially, we separate **GAAP** from **Non-GAAP** profitability throughout our analysis. While GAAP gross margin held exceptionally strong at **78.0%** in FY2025A and 9M 2026A (78.2% Adjusted in 9M 2026), GAAP operating income absorbed significant discrete charges: **$304.8M** net special operating items in FY2025A (primarily IP litigation and a $40.0M intangible impairment) and **$223.1M** in 9M 2026A (driven by a $220.2M Q3 IPR&D/fixed asset impairment). Below the operating line, GAAP pre-tax income also absorbed **$146.9M** in FY2025A ($99.8M JenaValve + $47.1M VIE) and **$163.6M** in 9M 2026A VIE investment impairments, plus a **$174.4M** California R&D tax credit valuation allowance in Q2 2026. Excluding special items, core Adjusted Operating Margin expanded to **30.6% in 9M 2026** (30.3% in Q3 2026) and management guides FY2026E Adjusted Operating Margin to the high end of **28%–29%** with **Adjusted Diluted EPS of $2.97–$3.05** (+18% YoY vs. $2.56 in FY2025A)."
)

add_chart("chart_02_revenue_and_growth.png",
          "Figure 2 — Continuing Operations Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)",
          "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case Model [ASSUMPTION].", width_in=5.8)
add_chart("chart_06_quarterly_momentum_2025_2026.png",
          "Figure 6 — Broad-Based 9M 2026 Operational Momentum Across Segments & Regions",
          "Q3 2026 Form 10-Q & Q3 2026 Earnings Release (filed Nov 4, 2026).", width_in=5.8)

doc.add_heading("3.2 Revenue Model & Forward Projection Assumptions [ASSUMPTION]", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Our 5-year forward Base Case (FY2027E–FY2031E, anchored off a guidance-aligned FY2026E bridge of **$6,800.7M**, +12.1% reported) projects total revenue compounding at **9.7% annually** to **$10,811.7M by FY2031E**—tightly aligned with management's ~10% long-term average annual growth framework:"
)
assump_bullets = [
    ("TAVR ($4,914.0M FY26E → $7,189.2M FY31E; 7.9% 5Y CAGR) [ASSUMPTION]: ",
     "FY26E grows +9.5% off FY25A ($4,487.7M), matching 9.0%–9.5% guidance. As Boston Scientific exit share gains annualize, FY27E–FY28E grow 8.5%/yr on progressive asymptomatic EARLY TAVR & finalized CMS NCD implementation, moderating to 8.0%/7.5%/7.0% across FY29E–FY31E as initial PROGRESS moderate-AS adoption layers in."),
    ("TMTT incl. IHFM ($795.6M FY26E → $2,265.7M FY31E; 23.3% 5Y CAGR) [ASSUMPTION]: ",
     "FY26E reaches $795.6M GAAP (~$785M ex-IHFM, exact midpoint of $780M–$790M guide). Scaling across PASCAL Precision TR (approved Oct 2026), EVOQUE transjugular, and SAPIEN M3 TMVR drives 32%/26%/23%/20% growth through FY30E ($1,953.2M vs. $2.0B management target) and 16% in FY31E ($2.27B, 21.0% of total sales)."),
    ("Surgical Structural Heart ($1,091.1M FY26E → $1,356.8M FY31E; 4.5% 5Y CAGR) [ASSUMPTION]: ",
     "Steady mid-single-digit expansion (5.0% tapering to 4.0%) led by INSPIRIS/MITRIS/KONECT RESILIA mix and initial contributions from AUTUS pediatric pulmonary valves and ECLIPTIS surgical LAA."),
    ("Geographic Diversification [ASSUMPTION]: ",
     "International revenue expands from 41.6% in FY25A to 44.0% by FY31E as Europe (26.3%) and Rest of World (12.7%) outpace mature U.S. (56.0%) and Japan (5.0%) growth."),
]
for al, ab in assump_bullets:
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Inches(0.2); p.paragraph_format.space_after = Pt(2.5)
    r1 = p.add_run("• " + al); r1.bold = True; r1.font.size = Pt(9.0); r1.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, ab, base_size=9.0)

# Table: Revenue Model (Product & Geo) extracted live from Excel
rev_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY31E
rev_hdrs = ["Revenue Model ($M)"] + [ws_rev.cell(5, c).value for c in rev_cols]
rev_rows = [
    ["TAVR"] + [f_curr(ws_rev.cell(6, c).value, 1) for c in rev_cols],
    ["   YoY Growth (%)"] + [f_pct(ws_rev.cell(7, c).value, 1) for c in rev_cols],
    ["TMTT (incl. IHFM)"] + [f_curr(ws_rev.cell(9, c).value, 1) for c in rev_cols],
    ["   YoY Growth (%)"] + [f_pct(ws_rev.cell(10, c).value, 1) for c in rev_cols],
    ["Surgical Structural Heart"] + [f_curr(ws_rev.cell(12, c).value, 1) for c in rev_cols],
    ["   YoY Growth (%)"] + [f_pct(ws_rev.cell(13, c).value, 1) for c in rev_cols],
    ["Total Net Sales"] + [f_curr(ws_rev.cell(15, c).value, 1) for c in rev_cols],
    ["   Total YoY Growth (%)"] + [f_pct(ws_rev.cell(16, c).value, 1) for c in rev_cols],
    ["United States"] + [f_curr(ws_rev.cell(20, c).value, 1) for c in rev_cols],
    ["Europe"] + [f_curr(ws_rev.cell(23, c).value, 1) for c in rev_cols],
    ["Japan"] + [f_curr(ws_rev.cell(26, c).value, 1) for c in rev_cols],
    ["Rest of World"] + [f_curr(ws_rev.cell(29, c).value, 1) for c in rev_cols],
]
add_styled_table(rev_hdrs, rev_rows, col_widths=[1.50] + [0.55]*10, bold_rows=[6], font_size=7.0)

add_chart("chart_03_revenue_by_product_stacked_area.png",
          "Figure 3 — Revenue by Product Group (FY2022A–FY2031E, Stacked Area)",
          "FY24/25 10-K Note 21, Q3 2026 10-Q; FY26E–FY31E Base Case Model [ASSUMPTION].", width_in=5.8)
add_chart("chart_04_revenue_by_geography_stacked_bar.png",
          "Figure 4 — Revenue by Geographic Region (FY2022A–FY2031E, Stacked Bar)",
          "FY24/25 10-K Note 21, Q3 2026 10-Q; FY26E–FY31E Base Case Model [ASSUMPTION].", width_in=5.8)

doc.add_heading("3.3 Profitability, Margin Expansion & Full Income Statement", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "We model steady, disciplined operating leverage across FY2027E–FY2031E [ASSUMPTION]: **GAAP Gross Margin** expands +130 bps from 78.1% (FY26E) to **79.4%** (FY31E) as TMTT manufacturing volumes scale and RESILIA tissue adoption widens; **SG&A** leverages -210 bps from 32.7% to **30.6%** across Edwards' established direct clinical field force; and **R&D** tapers gradually from 16.5% (CFO FY26E guide) to **15.5%** while growing in absolute dollars from $1.12B to $1.68B. Crucially, **Stock-Based Compensation (~2.4%–2.6% of sales)** remains fully expensed inside GAAP EBIT. Effective tax rate normalizes to **18.5%** in FY27E–FY31E (high end of management's 16%–19% range reflecting the permanent California R&D credit cap and Pillar Two). Base **Adjusted Diluted EPS** compounds at **14.9% annually** from **$2.97** (FY26E) to **$5.94** (FY31E), aided by $1.0B–$1.4B in annual share repurchases."
)

# Full Income Statement Table (FY23A-FY31E — 9 cols + label fits crisp!)
is_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY23A..LTM..FY31E
is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(5, c).value for c in is_cols]
is_rows = [
    ["Net Sales"] + [f_curr(ws_is.cell(6, c).value, 1) for c in is_cols],
    ["Cost of Sales"] + [f_curr(ws_is.cell(8, c).value, 1) for c in is_cols],
    ["Gross Profit"] + [f_curr(ws_is.cell(9, c).value, 1) for c in is_cols],
    ["   Gross Margin (%)"] + [f_pct(ws_is.cell(10, c).value, 1) for c in is_cols],
    ["SG&A Expenses"] + [f_curr(ws_is.cell(11, c).value, 1) for c in is_cols],
    ["R&D Expenses"] + [f_curr(ws_is.cell(13, c).value, 1) for c in is_cols],
    ["Special Operating Charges, net"] + [f_curr(ws_is.cell(15, c).value, 1) for c in is_cols],
    ["GAAP Operating Income (EBIT)"] + [f_curr(ws_is.cell(17, c).value, 1) for c in is_cols],
    ["   GAAP EBIT Margin (%)"] + [f_pct(ws_is.cell(18, c).value, 1) for c in is_cols],
    ["Memo: GAAP EBITDA"] + [f_curr(ws_is.cell(20, c).value, 1) for c in is_cols],
    ["Net Interest & Non-Op, net"] + [f_curr(ws_is.cell(26, c).value - ws_is.cell(17, c).value, 1) for c in is_cols],
    ["Pre-Tax Income (EBT)"] + [f_curr(ws_is.cell(26, c).value, 1) for c in is_cols],
    ["Income Tax Provision"] + [f_curr(ws_is.cell(27, c).value, 1) for c in is_cols],
    ["Net Income Attributable to EW"] + [f_curr(ws_is.cell(31, c).value, 1) for c in is_cols],
    ["Diluted Shares (M)"] + [f"{ws_is.cell(34, c).value:.1f}" for c in is_cols],
    ["GAAP Diluted EPS (Cont. Ops)"] + [f_px(ws_is.cell(36, c).value) for c in is_cols],
    ["Adjusted Operating Margin (%)"] + [f_pct(ws_is.cell(42, c).value, 1) for c in is_cols],
    ["Adjusted Diluted EPS (Non-GAAP)"] + [f_px(ws_is.cell(43, c).value) for c in is_cols],
]
add_styled_table(is_hdrs, is_rows, col_widths=[1.60] + [0.54]*10, bold_rows=[0, 2, 7, 13, 15, 17], font_size=6.8)

add_chart("chart_10_gross_and_operating_margins.png",
          "Figure 10 — Best-in-Class Gross Margin & GAAP vs. Adjusted Operating Margin Trajectory",
          "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", width_in=5.8)
add_chart("chart_11_ebitda_and_eps_growth.png",
          "Figure 11 — GAAP EBITDA ($M) & Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)",
          "FY24/25 10-K, Q3 2026 Release; FY26E–FY31E Base Case [ASSUMPTION].", width_in=5.8)
add_chart("chart_23_rd_and_sga_intensity.png",
          "Figure 23 — Operating Cost Discipline: R&D Intensity, SG&A Leverage & SBC (% of Sales)",
          "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", width_in=5.8)

doc.add_heading("3.4 Cash Flow Generation, Balance Sheet Fortress & Capital Allocation", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Edwards converts earnings into cash at an elite MedTech rate. Excluding FY2024's one-time Critical Care separation tax and working-capital drag ($542.3M CFO), Operating Cash Flow rebounded to **$1,595.2M in FY2025A** and **$1,716.9M on an LTM Q3 2026 basis** ($1,424.1M Levered FCF, 21.3% FCF margin). Modeling CapEx at 4.2% of sales in FY26E–FY27E (Valencia, Spain facility buildout) tapering to 3.8% by FY31E and disciplined working capital (DSO 41.5d→39.0d, DIO 285d→245d, DPO 56d), **Levered Free Cash Flow more than doubles from $1,575.0M in FY26E to $3,310.6M in FY31E** (30.6% FCF margin; cumulative 5-year FY27E–FY31E FCF of **$13.19B**). With zero cash dividends and only $598.8M of 4.300% Senior Notes due June 2028 (plus an undrawn $750M 5-year revolver refreshed Nov 19, 2026), Edwards easily self-funds $6.0B in projected FY27E–FY31E share repurchases while building Cash & ST Investments above $11.4B by FY31E [ASSUMPTION]."
)

cf_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY23A..LTM..FY31E
cf_hdrs = ["Cash Flow Summary ($M)"] + [ws_cf.cell(5, c).value for c in cf_cols]
cf_rows = [
    ["Net Income (Cont. Ops Proj.)"] + [f_curr(ws_cf.cell(6, c).value, 1) for c in cf_cols],
    ["Depreciation & Amortization"] + [f_curr(ws_cf.cell(7, c).value, 1) for c in cf_cols],
    ["Stock-Based Compensation"] + [f_curr(ws_cf.cell(8, c).value, 1) for c in cf_cols],
    ["Working Capital & Non-Cash"] + [f_curr(ws_cf.cell(9, c).value + ws_cf.cell(10, c).value, 1) for c in cf_cols],
    ["Cash from Operations (CFO)"] + [f_curr(ws_cf.cell(11, c).value, 1) for c in cf_cols],
    ["Capital Expenditures"] + [f_curr(ws_cf.cell(14, c).value, 1) for c in cf_cols],
    ["Levered Free Cash Flow"] + [f_curr(ws_cf.cell(18, c).value, 1) for c in cf_cols],
    ["   FCF Margin (% of Sales)"] + [f_pct(ws_cf.cell(19, c).value, 1) for c in cf_cols],
    ["Share Repurchases"] + [f_curr(ws_cf.cell(22, c).value, 1) for c in cf_cols],
    ["Ending Cash & Equivalents"] + [f_curr(ws_cf.cell(29, c).value, 1) for c in cf_cols],
]
add_styled_table(cf_hdrs, cf_rows, col_widths=[1.60] + [0.54]*10, bold_rows=[4, 6, 9], font_size=6.8)

add_chart("chart_12_free_cash_flow_and_conversion.png",
          "Figure 12 — Cash Generation: CFO, Levered Free Cash Flow & FCF Margin (FY2023A–FY2031E)",
          "FY25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", width_in=5.8)
add_chart("chart_25_balance_sheet_and_working_capital.png",
          "Figure 25 — Fortress Net Cash Balance Sheet & Share Repurchase Trajectory",
          "FY24/25 10-K, Q3 2026 10-Q; FY26E–FY31E Base Case [ASSUMPTION].", width_in=5.8)

doc.add_heading("3.5 Bear / Base / Bull Scenario Analysis", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Our integrated model is controlled by a single workbook-wide `Case` selector (`Scenarios!C4`), allowing real-time stress testing across Bear (`Case=1`), Base (`Case=2`), and Bull (`Case=3`) operating regimes. The table and chart below summarize exact recalculated outputs across all three scenarios:"
)
sc_tbl_rows = [
    ["Bear Case (Case=1)", "25%", f_pct(ws_val["C19"].value), f_pct(ws_val["D19"].value), "$9,231.8", "$3.02", f_px(ws_val["E19"].value), f_px(ws_val["F19"].value), f_px(ws_val["G19"].value)],
    ["Base Case (Case=2)", "55%", f_pct(ws_val["C20"].value), f_pct(ws_val["D20"].value), "$10,811.7", "$3.42", f_px(ws_val["E20"].value), f_px(ws_val["F20"].value), f_px(ws_val["G20"].value)],
    ["Bull Case (Case=3)", "20%", f_pct(ws_val["C21"].value), f_pct(ws_val["D21"].value), "$12,508.3", "$3.83", f_px(ws_val["E21"].value), f_px(ws_val["F21"].value), f_px(ws_val["G21"].value)],
    ["Prob.-Weighted EV", "100%", f_pct(ws_val["C22"].value), f_pct(ws_val["D22"].value), "—", "$3.40", f_px(ws_val["E22"].value), f_px(ws_val["F22"].value), f_px(ws_val["G22"].value)],
]
add_styled_table(
    ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E EBIT%", "FY31E Rev", "FY27E EPS", "DCF Blend", "Comps Px", "Target ($/sh)"],
    sc_tbl_rows, col_widths=[1.25, 0.50, 0.72, 0.74, 0.78, 0.68, 0.75, 0.75, 0.83], bold_rows=[1, 3], font_size=7.6
)
add_chart("chart_14_scenario_revenue_and_ebit.png",
          "Figure 14 — Bear / Base / Bull FY2031E Scale, Margins & Implied Share Prices",
          "EW_Financial_Model (Scenarios Case 1/2/3 & Valuation Summary) [ASSUMPTION].", width_in=5.8)

# ===========================================================================
# SECTION 4: VALUATION ANALYSIS (WACC, DCF, COMPS, FOOTBALL FIELD)
# ===========================================================================
doc.add_page_break()
doc.add_heading("4. Valuation Analysis & 12-Month Price Target", level=1)

doc.add_heading("4.1 Gross-Capitalization WACC Build (9.05%)", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "We compute WACC strictly on **gross capitalization** (`Market Cap E + Total Gross Debt D + Preferred P`, excluding NCI from parent WACC and deducting NCI in the equity bridge). Anchored on the **4.94% 10-year U.S. Treasury yield** (`^TNX`, Nov 27, 2026), EW's 5-year monthly levered beta of **0.832** (`yfinance`), and a 5.00% U.S. ERP [ASSUMPTION], CAPM Cost of Equity is **9.10%**. With $598.8M of gross debt (0.96% weight; ASC 842 operating lease liabilities excluded) at a 5.45% pre-tax market YTM (4.31% after 21.0% federal tax), consolidated **WACC = 9.05%**."
)
wacc_rows = [
    ["Risk-Free Rate (10Y US Treasury, ^TNX)", f_pct(ws_wacc["C6"].value, 2), "Market Value of Equity (E, Diluted)", f_curr(ws_wacc["C20"].value, 1), f_pct(ws_wacc["D20"].value, 2)],
    ["Levered Equity Beta (5Y Monthly)", f"{ws_wacc['C7'].value:.3f}x", "Total Gross Debt (D, Excl. Leases)", f_curr(ws_wacc["C21"].value, 1), f_pct(ws_wacc["D21"].value, 2)],
    ["Equity Risk Premium (US Mature Mkt)", f_pct(ws_wacc["C8"].value, 2), "Preferred Stock (P)", f_curr(ws_wacc["C22"].value, 1), f_pct(ws_wacc["D22"].value, 2)],
    ["CAPM Cost of Equity (Ke)", f_pct(ws_wacc["C9"].value, 2), "Total Gross Capitalization (E+D+P)", f_curr(ws_wacc["C23"].value, 1), f_pct(ws_wacc["D23"].value, 2)],
    ["After-Tax Cost of Debt (Kd × (1-21%))", f_pct(ws_wacc["C15"].value, 2), "Weighted Average Cost of Capital (WACC)", "—", f_pct(ws_wacc["C30"].value, 2)],
]
add_styled_table(["Cost Component", "Rate", "Capitalization Component", "Amount ($M)", "Weight / Out"],
                 wacc_rows, col_widths=[2.20, 0.80, 2.15, 1.05, 0.80], bold_rows=[3, 4], right_align_from=1, font_size=7.8)

doc.add_heading("4.2 Discounted Cash Flow (DCF) Valuation & TV Concentration Disclosure", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Because ~11 months of FY2026 are already completed as of November 28, 2026, our DCF discounts five full forward years (**FY2027E–FY2031E**) using the **mid-year convention** (`t = 0.5..4.5`), while retaining SBC as a real expense. Perpetuity Terminal Value (`g = 3.00% <= 3.5%` institutional cap and `< 4.94% Rf`) is discounted consistently at **mid-year `N - 0.5 = 4.5`**, whereas our Exit Multiple Terminal Value (`21.0x FY31E EBITDA`) is discounted strictly at **end-of-year `N = 5.0`**. **Diagnostic Disclosure:** Perpetuity TV represents **78.5% of Implied EV** (`validate_dcf.py` diagnostic warning vs. 50%–70% mature-company benchmark). We intentionally do NOT tune WACC or `g` to suppress this warning—the 78.5% share reflects EW's high Year-5 growth (+8.4%) and post-2031 structural heart runway, and is rigorously cross-checked via Exit Multiple DCF (`$113.88/sh`) and Trading Comps (`$99.02/sh`)."
)

# DCF Explicit UFCF Table (FY27E-FY31E -> DCF cols D..H = 4..8)
dcf_c = [4, 5, 6, 7, 8]
dcf_hdrs = ["Base Case DCF UFCF Build ($M)"] + [ws_dcf.cell(22, c).value for c in dcf_c] + ["5Y Total"]
dcf_rows = [
    ["Revenue"] + [f_curr(ws_dcf.cell(23, c).value, 1) for c in dcf_c] + [f_pct(ws_dcf["I23"].value, 1) + " CAGR"],
    ["GAAP EBIT (SBC Expensed)"] + [f_curr(ws_dcf.cell(25, c).value, 1) for c in dcf_c] + ["—"],
    ["Less: Cash Taxes on EBIT (18.5%)"] + [f_curr(-ws_dcf.cell(28, c).value, 1) for c in dcf_c] + ["—"],
    ["NOPAT"] + [f_curr(ws_dcf.cell(29, c).value, 1) for c in dcf_c] + ["—"],
    ["Plus: D&A"] + [f_curr(ws_dcf.cell(30, c).value, 1) for c in dcf_c] + ["—"],
    ["Less: CapEx"] + [f_curr(-ws_dcf.cell(32, c).value, 1) for c in dcf_c] + ["—"],
    ["Less: ΔNWC"] + [f_curr(-ws_dcf.cell(33, c).value, 1) for c in dcf_c] + ["—"],
    ["Unlevered Free Cash Flow (UFCF)"] + [f_curr(ws_dcf.cell(34, c).value, 1) for c in dcf_c] + [f_curr(ws_dcf["I34"].value, 1)],
    ["Discount Factor (Mid-Year, 9.05%)"] + [f"{ws_dcf.cell(37, c).value:.4f}" for c in dcf_c] + ["—"],
    ["Present Value of Explicit UFCF"] + [f_curr(ws_dcf.cell(38, c).value, 1) for c in dcf_c] + [f_curr(ws_dcf["I38"].value, 1)],
]
add_styled_table(dcf_hdrs, dcf_rows, col_widths=[2.14] + [0.81]*6, bold_rows=[7, 9], font_size=7.6)

# DCF Bridge Comparison Table (Perpetuity vs Exit Multiple)
br_rows = [
    ["PV of Explicit 5Y UFCFs (FY27E–FY31E)", f_curr(ws_dcf["C42"].value, 1), f_curr(ws_dcf["H42"].value, 1)],
    ["Undiscounted Terminal Value", f_curr(ws_dcf["C44"].value, 1), f_curr(ws_dcf["H44"].value, 1)],
    ["PV of Terminal Value (Perp: N-0.5=4.5 | Exit: N=5.0)", f_curr(ws_dcf["C46"].value, 1), f_curr(ws_dcf["H46"].value, 1)],
    ["Implied Enterprise Value (EV)", f_curr(ws_dcf["C47"].value, 1), f_curr(ws_dcf["H47"].value, 1)],
    ["   Terminal Value % of Implied EV", f_pct(ws_dcf["C48"].value, 1), f_pct(ws_dcf["H48"].value, 1)],
    ["Plus: Net Bridge (+$4,644.7M Cash/ST + $262.6M LT Inv - $598.8M Debt - $100.4M NCI)", f_curr(ws_dcf["C16"].value, 1), f_curr(ws_dcf["H49"].value, 1)],
    ["Implied Equity Value ($M)", f_curr(ws_dcf["C53"].value, 1), f_curr(ws_dcf["H53"].value, 1)],
    ["Fully Diluted Shares (TSM at $106.00: 575.6M Basic + 3.5M RSU + 2.06M Opt)", f"{ws_dcf['C9'].value:.2f}M", f"{ws_dcf['C9'].value:.2f}M"],
    ["Implied Share Price ($/share)", f_px(ws_dcf["C54"].value), f_px(ws_dcf["H54"].value)],
    ["Implied Return vs. Current ($106.00)", f"{ws_dcf['C55'].value*100:+.1f}%", f"{ws_dcf['H55'].value*100:+.1f}%"],
]
add_styled_table(["Enterprise-to-Equity Valuation Bridge ($M)", "Perpetuity Growth (g = 3.00%)", "Exit Multiple (21.0x FY31E EBITDA)"],
                 br_rows, col_widths=[3.70, 1.65, 1.65], bold_rows=[3, 6, 8], font_size=7.9)

add_chart("chart_29_dcf_value_bridge_waterfall.png",
          "Figure 29 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge Waterfall",
          "EW_Financial_Model (DCF tab; Q3 2026 10-Q bridge items; 581.16M diluted shares).", width_in=5.8)
add_chart("chart_28_dcf_sensitivity_heatmap.png",
          "Figure 28 — Perpetuity DCF 5×5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate ($/sh)",
          "EW_Financial_Model (DCF!B60:G65, live SUMPRODUCT formulas; Center = $77.89).", width_in=5.4)
add_chart("chart_33_exit_multiple_sensitivity_heatmap.png",
          "Figure 33 — Exit Multiple DCF 5×5 Sensitivity Heatmap: WACC vs. Exit EV/EBITDA ($/sh)",
          "EW_Financial_Model (DCF!B69:G74, End-of-Year N=5.0 TV; Center = $113.88).", width_in=5.4)

doc.add_heading("4.3 Comparable Company Analysis (7 MedTech Peers)", level=2)
p = doc.add_paragraph()
add_formatted_runs(p,
    "Across 7 large-cap MedTech peers (`MDT`, `ABT`, `BSX`, `SYK`, `ISRG`, `ZBH`, `BDX`; market close November 27, 2026), Edwards leads the entire cohort in **Gross Margin (78.0% vs. 65.7% peer median)** and delivers roughly **2x median revenue growth** (12.1% FY26E vs. 5.4% peer median). Consequently, valuing EW at broad peer medians (13.9x EV/EBITDA / 15.4x NTM P/E) would understate its wide moat, while Intuitive Surgical (`ISRG`, 32.5x EV/EBITDA / 34.5x NTM P/E on 21.7% growth) represents an appropriate upper ceiling. Our quality-adjusted target multiples of **22.0x FY27E EBITDA ($98.85/sh)** and **29.0x FY27E Adjusted EPS ($99.18/sh)** sit cleanly between Stryker (`SYK`, 18.6x / 20.5x) and `ISRG` [ASSUMPTION]."
)

comp_hdrs = ["Company", "Tkr", "Price", "EV ($B)", "GM%", "EBITDA%", "Growth", "EV/Rev", "EV/EBITDA", "NTM P/E"]
comp_rows = []
for r in list(range(6, 13)) + list(range(14, 19)) + [20]:
    nm = ws_comp.cell(r, 1).value
    if len(nm) > 25: nm = nm[:24] + "."
    tkr = ws_comp.cell(r, 2).value
    px = f_px(ws_comp.cell(r, 3).value) if ws_comp.cell(r, 3).value else "—"
    ev = f"${ws_comp.cell(r, 6).value/1000:.1f}B"
    gm_s = f_pct(ws_comp.cell(r, 9).value, 1)
    eb_s = f_pct(ws_comp.cell(r, 10).value, 1)
    gr_s = f_pct(ws_comp.cell(r, 11).value, 1)
    evr = f_mult(ws_comp.cell(r, 12).value)
    eve = f_mult(ws_comp.cell(r, 13).value)
    pe = f_mult(ws_comp.cell(r, 15).value)
    comp_rows.append([nm, tkr, px, ev, gm_s, eb_s, gr_s, evr, eve, pe])
add_styled_table(comp_hdrs, comp_rows, col_widths=[1.62, 0.44, 0.62, 0.62, 0.56, 0.64, 0.58, 0.60, 0.68, 0.64],
                 bold_rows=[9, 12], right_align_from=2, font_size=7.3)

add_chart("chart_30_comps_growth_vs_multiple.png",
          "Figure 30 — MedTech Benchmarking: Revenue Growth vs. EV/EBITDA (Bubble = Gross Margin)",
          "yfinance close 2026-11-27 & EW_Financial_Model (Comparable Companies tab).", width_in=5.8)
add_chart("chart_31_peer_multiples_comparison.png",
          "Figure 31 — Peer Trading Multiples Comparison (EV/EBITDA & Forward NTM P/E)",
          "yfinance close 2026-11-27 & EW_Financial_Model (Comparable Companies tab).", width_in=5.8)

doc.add_heading("4.4 Blended Valuation Reconciliation & Football Field", level=2)
val_rows = []
for r in range(6, 12):
    val_rows.append([
        ws_val.cell(r, 1).value,
        f_px(ws_val.cell(r, 2).value),
        f_px(ws_val.cell(r, 3).value),
        f_px(ws_val.cell(r, 4).value),
        f_pct(ws_val.cell(r, 5).value, 0),
        f_px(ws_val.cell(r, 7).value),
    ])
add_styled_table(["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base"],
                 val_rows, col_widths=[3.10, 0.78, 0.80, 0.78, 0.64, 0.90], bold_rows=[5], font_size=8.0)

add_chart("chart_32_valuation_football_field.png",
          "Figure 32 — Valuation Football Field: Multi-Methodology Price Ranges vs. Current ($106.00) & Target ($97.00)",
          "EW_Financial_Model (Valuation Summary tab); NYSE close 2026-11-27 [ASSUMPTION].", width_in=5.9)

# ===========================================================================
# APPENDIX A: EXTENDED BALANCE SHEET SCHEDULE (FY2023A–FY2031E)
# ===========================================================================
doc.add_page_break()
doc.add_heading("Appendix A: Consolidated Balance Sheet Schedule (FY2023A–FY2031E)", level=1)
bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY23A, FY24A, FY25A, Q3 26A, FY26E..FY31E
bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in bs_cols]
bs_rows = [
    ["Cash & Cash Equivalents"] + [f_curr(ws_bs.cell(6, c).value, 1) for c in bs_cols],
    ["Short-Term Investments"] + [f_curr(ws_bs.cell(7, c).value, 1) for c in bs_cols],
    ["Accounts Receivable, net"] + [f_curr(ws_bs.cell(8, c).value, 1) for c in bs_cols],
    ["Inventories"] + [f_curr(ws_bs.cell(10, c).value, 1) for c in bs_cols],
    ["Total Current Assets"] + [f_curr(ws_bs.cell(13, c).value, 1) for c in bs_cols],
    ["Long-Term Investments"] + [f_curr(ws_bs.cell(14, c).value, 1) for c in bs_cols],
    ["PP&E, net"] + [f_curr(ws_bs.cell(15, c).value, 1) for c in bs_cols],
    ["Goodwill & Intangibles, net"] + [f_curr(ws_bs.cell(17, c).value + ws_bs.cell(18, c).value, 1) for c in bs_cols],
    ["TOTAL ASSETS"] + [f_curr(ws_bs.cell(21, c).value, 1) for c in bs_cols],
    ["Total Current Liabilities"] + [f_curr(ws_bs.cell(28, c).value, 1) for c in bs_cols],
    ["Long-Term Debt"] + [f_curr(ws_bs.cell(29, c).value, 1) for c in bs_cols],
    ["TOTAL LIABILITIES"] + [f_curr(ws_bs.cell(33, c).value, 1) for c in bs_cols],
    ["EW Stockholders' Equity"] + [f_curr(ws_bs.cell(40, c).value, 1) for c in bs_cols],
    ["Noncontrolling Interest (VIE)"] + [f_curr(ws_bs.cell(41, c).value, 1) for c in bs_cols],
    ["TOTAL STOCKHOLDERS' EQUITY"] + [f_curr(ws_bs.cell(42, c).value, 1) for c in bs_cols],
    ["Balance Check (Assets - L&E)"] + [f_curr(ws_bs.cell(44, c).value, 2) for c in bs_cols],
]
add_styled_table(bs_hdrs, bs_rows, col_widths=[1.60] + [0.54]*10, bold_rows=[4, 8, 11, 14, 15], font_size=6.8)

# ===========================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
# ===========================================================================
doc.add_heading("Appendix B: Data Sources & References", level=1)
sources_list = [
    ("Edwards Lifesciences FY2025 Form 10-K (filed Feb 25, 2026) — SEC EDGAR CIK 0001099800",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980026000009/ew-20251231.htm"),
    ("Edwards Lifesciences Q3 2026 Form 10-Q (filed Nov 4, 2026) — SEC EDGAR",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980026000054/ew-20260930.htm"),
    ("Edwards Lifesciences 2026 Definitive Proxy Statement (DEF 14A, filed Mar 26, 2026) — SEC EDGAR",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980026000015/ew-20260326.htm"),
    ("Edwards Lifesciences FY2024 Form 10-K (filed Feb 28, 2025; FY22–FY24 Cont. Ops) — SEC EDGAR",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980025000005/ew-20241231.htm"),
    ("Edwards Lifesciences Form 8-K: $750M Amended & Restated Credit Agreement (Nov 19, 2026) — SEC EDGAR",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980026000057/ew-20261119.htm"),
    ("Edwards Lifesciences Form 8-K: Appointment of CFO Theodora 'Doretta' Mistras (May 4, 2026) — SEC EDGAR",
     "https://www.sec.gov/Archives/edgar/data/1099800/000109980026000023/ew-20260502.htm"),
    ("Edwards Lifesciences Q3 2026 Earnings Release & Non-GAAP Reconciliations (Nov 4, 2026)",
     "https://ir.edwards.com/news/news-details/2026/Edwards-Lifesciences-Reports-Third-Quarter-Results/default.aspx"),
    ("Edwards Lifesciences Q3 2026 Earnings Conference Call Transcript (Nov 4, 2026) — The Motley Fool",
     "https://www.fool.com/earnings/call-transcripts/2026/11/05/edwards-life-ew-q3-2026-earnings-call-transcript/"),
    ("FDA Approves Edwards Lifesciences SAPIEN M3 TMVR System (Dec 23, 2025) — Edwards IR",
     "https://ir.edwards.com/news/news-details/2025/FDA-Approves-Edwards-Lifesciences-SAPIEN-M3-Mitral-Valve-Replacement-System-as-First-Transseptal-Transcatheter-Therapy/default.aspx"),
    ("CMS Finalizes Anticipated Updates to National Coverage of TAVI (Sept 11, 2026) — TCTMD",
     "https://www.tctmd.com/news/cms-finalizes-anticipated-updates-national-coverage-tavi"),
    ("TCT 2026: PROGRESS Trial Shows Benefit for TAVI in Moderate AS (Nov 2, 2026) — Cardiovascular News",
     "https://cardiovascularnews.com/tct-2026-progress-trial-shows-benefit-for-tavi-in-moderate-as/"),
    ("FTC Statement on Federal Court Injunction Halting Edwards / JenaValve Deal (Jan 12, 2026) — FTC.gov",
     "https://www.ftc.gov/news-events/news/press-releases/2026/01/statement-ftc-victory-halting-anticompetitive-medical-device-deal"),
    ("FTC Secures $12M HSR Civil Penalties Regarding JC Medical Transaction (Jul 13, 2026) — FTC.gov",
     "https://www.ftc.gov/news-events/news/press-releases/2026/07/ftc-secures-12-million-penalties-pre-merger-reporting-act-violations"),
]
for idx, (label, url) in enumerate(sources_list, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2.5)
    rn = p.add_run(f"{idx}. ")
    rn.bold = True; rn.font.size = Pt(8.5); rn.font.color.rgb = RGB_NAVY
    add_hyperlink(p, label, url)

p_mkt = doc.add_paragraph()
p_mkt.paragraph_format.space_before = Pt(3)
add_formatted_runs(p_mkt, "14. **Market Pricing, Beta, Treasury Yield & Peer Consensus (`EW`, `MDT`, `ABT`, `BSX`, `SYK`, `ISRG`, `ZBH`, `BDX`, `^TNX`):** Closing market data as of November 27, 2026 via NYSE / `yfinance` API.", base_size=8.5)

# ===========================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# ===========================================================================
doc.add_heading("Appendix C: Disclosures & Important Disclaimers", level=1)
add_callout_box(
    "IMPORTANT NOTICE — DRAFT RESEARCH DOCUMENT FOR INTERNAL ANALYST REVIEW ONLY",
    "1. **Draft Status & Not Investment Advice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved by supervisory research review, does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, and may not be distributed externally prior to formal institutional compliance sign-off.\n"
    "2. **Methodology, Assumptions & Unverified Data:** All historical financials are sourced from Edwards Lifesciences Corporation's primary SEC filings (FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, 2026 DEF 14A, and 2026 Form 8-K filings) and official earnings releases. Forward financial projections, TAM estimates, market-share figures, and valuation multiples marked `[ASSUMPTION]` reflect analyst estimates subject to material uncertainty. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is treated as a real economic expense in all DCF cash flows.\n"
    "3. **Standardized Rating System:** Buy (`>= +15.0%` 12-month expected return), Hold (`-10.0% to +15.0%`), Sell (`<= -10.0%`). Actual market performance may differ materially due to clinical, regulatory, reimbursement, competitive, tariff, or interest-rate developments.\n"
    "4. **Review & Sign-Off Block:**\n"
    "   • **Lead Research Analyst:** `[ANALYST NAME — REVIEW REQUIRED]`\n"
    "   • **Supervisory / Compliance Review:** `[SUPERVISORY REVIEW — PENDING]`\n"
    "   • **Draft Completion Date:** November 28, 2026 (`[DATE]`)",
    bg_hex=HEX_WARN, border_hex=HEX_RED
)

doc.save(OUT_DOCX)
print(f"Successfully assembled institutional DOCX report: {OUT_DOCX}")
