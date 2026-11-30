#!/usr/bin/env python3
"""
MercadoLibre, Inc. (NASDAQ: MELI) — Institutional Initiation Report Assembler (Task 5)
Programmatically builds MELI_Initiation_Report_2026-11-28.docx using python-docx +
openpyxl (data_only=True) reading cached values from MELI_Financial_Model_2026-11-28.xlsx,
Task 1 research prose, Task 3 valuation analysis, and all 18 300-DPI PNG charts (<= 6.0" wide).
"""
from pathlib import Path
import re
import json
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT      = Path("/home/antigravity/edipal/equity-research")
MELI_DIR  = ROOT / "research/companies/MELI"
XLSX_PATH = MELI_DIR / "models/MELI_Financial_Model_2026-11-28.xlsx"
T1_PATH   = MELI_DIR / "reports/MELI_Research_Document_2026-11-28.md"
T3_PATH   = MELI_DIR / "reports/MELI_Valuation_Analysis_2026-11-28.md"
CHART_DIR = MELI_DIR / "reports/charts"
OUT_DOCX  = MELI_DIR / "reports/MELI_Initiation_Report_2026-11-28.docx"
SUMMARY   = json.load(open(MELI_DIR / "data/model_summary.json"))

# Brand Colors
HEX_NAVY  = "1F4E79"
HEX_HDR   = "D9E1F2"
HEX_TOT   = "BDD7EE"
HEX_SUB   = "F2F2F2"
HEX_RED   = "B22222"
RGB_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK  = RGBColor(0x22, 0x22, 0x22)
RGB_GREY  = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1E, 0x7E, 0x34)
RGB_RED   = RGBColor(0xB2, 0x22, 0x22)

# ── XML Helpers ──────────────────────────────────────────────────────────────
def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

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

def add_field(run, field_instruction: str):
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

def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.extend([rFonts, color, u, sz])
    t = OxmlElement("w:t"); t.text = text
    r.extend([rPr, t])
    hl.append(r)
    paragraph._p.append(hl)

def add_clean_runs(paragraph, text: str, base_size=9.5, base_color=RGB_DARK):
    """Parse **bold**, *italic*, and `code` cleanly without leaving any raw markdown tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
            run.font.name = "Calibri"
            run.font.size = Pt(base_size)
            run.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    run = paragraph.add_run(sp[1:-1])
                    run.italic = True
                else:
                    run = paragraph.add_run(sp)
                run.font.name = "Calibri"
                run.font.size = Pt(base_size)
                run.font.color.rgb = base_color

def add_section_heading(doc, title: str, level: int = 1):
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else 8)
    p.paragraph_format.space_after  = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RGB_NAVY
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    return p

def add_para(doc, text: str, space_after=5, size=9.5, bullet=False):
    p = doc.add_paragraph(style="List Bullet" if bullet else None)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_clean_runs(p, text, base_size=size)
    return p

def add_chart(doc, fname: str, caption: str, source: str, width_inches: float = 5.95):
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after  = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after  = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after  = Pt(7)
    sr = sp.add_run(f"Source: {source.replace('`', '')}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8); sr.font.color.rgb = RGB_GREY

def add_styled_table(doc, headers, rows, caption=None, source=None, highlight_rows=None, col_widths=None, font_size=8.2, pad_v=40):
    highlight_rows = set(highlight_rows or [])
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after  = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=pad_v, bottom=pad_v, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = HEX_TOT if is_hl else (HEX_SUB if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt)
            r.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after  = Pt(7)
        sr = sp.add_run(f"Source: {source.replace('`', '')}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8); sr.font.color.rgb = RGB_GREY
    return tbl

def fmt_m(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"

def fmt_p(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"{v*100:.1f}%"

def fmt_x(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"{v:.1f}x"

def fmt_d2(v):
    if v is None or isinstance(v, str): return str(v or "—")
    return f"${v:,.2f}"

# ── Load Audited Excel Cached Values ─────────────────────────────────────────
wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_scen = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

# ── Initialize Document ──────────────────────────────────────────────────────
doc = Document()
for sec in doc.sections:
    sec.page_width   = Inches(8.5)
    sec.page_height  = Inches(11.0)
    sec.top_margin   = Inches(0.75)
    sec.bottom_margin= Inches(0.75)
    sec.left_margin  = Inches(0.85)
    sec.right_margin = Inches(0.85)
    sec.different_first_page_header_footer = False

    # Running Header
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY | MercadoLibre, Inc. (NASDAQ: MELI) | Initiating Coverage | 2026-11-28")
    hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = RGB_GREY

    # Running Footer with Draft Banner + Page X of Y
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)    |    Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(8); fr1.font.color.rgb = RGB_GREY
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = RGB_GREY
    add_field(r_pg, "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(8); fr2.font.color.rgb = RGB_GREY
    r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8); r_np.font.color.rgb = RGB_GREY
    add_field(r_np, "NUMPAGES")

# Default Normal style = Calibri
normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(9.5)

# =============================================================================
# PAGE 1: INITIATING COVERAGE TEARSHEET
# =============================================================================
# Draft Alert Banner
p_draft = doc.add_paragraph()
p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(4)
rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rd.bold = True; rd.font.name = "Calibri"; rd.font.size = Pt(9); rd.font.color.rgb = RGB_RED

# Top Navy Institutional Header Bar
hdr_tbl = doc.add_table(rows=1, cols=2)
hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
c_l, c_r = hdr_tbl.rows[0].cells
set_cell_bg(c_l, HEX_NAVY); set_cell_bg(c_r, HEX_NAVY)
set_cell_margins(c_l, 80, 80, 100, 80); set_cell_margins(c_r, 80, 80, 80, 100)
c_l.width = Inches(4.6); c_r.width = Inches(2.2)
pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(1)
rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.bold = True; rl1.font.size = Pt(10); rl1.font.color.rgb = RGBColor(0xFF, 0xD7, 0x00)
rl2 = pl.add_run("MercadoLibre, Inc. (NASDAQ: MELI)\n"); rl2.bold = True; rl2.font.size = Pt(15); rl2.font.color.rgb = RGB_WHITE
rl3 = pl.add_run("Consumer Discretionary / LatAm E-Commerce & Fintech Ecosystem"); rl3.italic = True; rl3.font.size = Pt(9); rl3.font.color.rgb = RGB_WHITE

pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(1)
rr1 = pr.add_run("RATING: BUY\n"); rr1.bold = True; rr1.font.size = Pt(13); rr1.font.color.rgb = RGBColor(0x90, 0xEE, 0x90)
rr2 = pr.add_run("12M Target: $2,050.00 (+33.7%)\n"); rr2.bold = True; rr2.font.size = Pt(10); rr2.font.color.rgb = RGB_WHITE
rr3 = pr.add_run("Date: November 28, 2026"); rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGB_WHITE

# Two-column Rating Box + Figure 1 Stock Chart
p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(3)
top_tbl = doc.add_table(rows=1, cols=2)
top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tc_left, tc_right = top_tbl.rows[0].cells
tc_left.width = Inches(2.55); tc_right.width = Inches(4.25)
set_cell_bg(tc_left, HEX_SUB)
set_cell_margins(tc_left, 65, 65, 85, 85)
set_cell_margins(tc_right, 20, 20, 60, 20)

# Rating Box contents
box_lines = [
    ("Rating:", "BUY (>= +15% Threshold)"),
    ("Price (2026-11-27):", "$1,532.92"),
    ("12M Target Price:", "$2,050.00 (+33.7%)"),
    ("52-Week Range:", "$1,333.54 – $2,342.00"),
    ("Market Cap:", "$77.71B (50.70M sh)"),
    ("Corporate EV:", "$71.82B (+$5.89B Net Cash)"),
    ("Consolidated EV*:", "$82.64B (incl. Fintech Debt)"),
    ("FY2027E P/E | EV/EBITDA:", "21.6x | 11.3x (Corp EV)"),
    ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
    ("Status:", "DRAFT — INTERNAL REVIEW"),
]
for idx, (k, v) in enumerate(box_lines):
    bp = tc_left.paragraphs[0] if idx == 0 else tc_left.add_paragraph()
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(2)
    rk = bp.add_run(k + " "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.color.rgb = RGB_NAVY
    rv = bp.add_run(v); rv.bold = (idx in (0, 2)); rv.font.name = "Calibri"; rv.font.size = Pt(8.2)
    rv.font.color.rgb = RGB_GREEN if idx == 0 else RGB_DARK

# Right cell: Figure 1 Stock Chart
rp1 = tc_right.paragraphs[0]; rp1.paragraph_format.space_after = Pt(1)
rc1 = rp1.add_run("Figure 1 - MercadoLibre (MELI) 2-Year Stock Performance vs. Benchmarks")
rc1.bold = True; rc1.font.size = Pt(8.0); rc1.font.color.rgb = RGB_NAVY
rp2 = tc_right.add_paragraph(); rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp2.paragraph_format.space_after = Pt(1)
rp2.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.25))
rp3 = tc_right.add_paragraph(); rp3.paragraph_format.space_after = Pt(0)
rs1 = rp3.add_run("Source: Yahoo Finance daily closes through 2026-11-27; draft target price [ASSUMPTION].")
rs1.italic = True; rs1.font.size = Pt(6.8); rs1.font.color.rgb = RGB_GREY

# Section Bar + Thesis Headline
p_bar = doc.add_paragraph()
p_bar.paragraph_format.space_before = Pt(3); p_bar.paragraph_format.space_after = Pt(2)
rbar = p_bar.add_run("INITIATING COVERAGE — BUY | BUYING LATIN AMERICA'S DIGITAL OPERATING SYSTEM AT THE FY2026 MARGIN TROUGH")
rbar.bold = True; rbar.font.size = Pt(9.0); rbar.font.color.rgb = RGB_NAVY

# 4 Quantified Tearsheet Bullets
p1_bullets = [
    "■ **45%+ Top-Line Hypergrowth at $40B+ Scale:** Q3 2026 net revenues and financial income grew 45.1% YoY (+40.8% FXN) to $10,750M (LTM $38,523M; FY26E $41,978M [ASSUMPTION]), extending MELI's streak past 30 straight quarters of >30% growth (Q3 2026 10-Q). Ecosystemic users (shopping + banking) grew +33% YoY and generate 3–4x ARPU, while LatAm e-commerce penetration (~14%) remains half US/China levels.",
    "■ **Deliberate Reinvestment Mispriced as Structural Decay:** Shares fell ~35% from $2,342 to $1,532.92 after GAAP EBIT margin troughed at 6.3% in Q3'26 (FY26E 6.7% [ASSUMPTION]) alongside Brazil's Oct 25 election volatility. Yet Brazil R$19–R$79 free shipments turned variable-contribution positive in Sep 2026, local shipping cost/unit fell 14%, Mercado Ads surged +58% YoY USD, and AI productivity cut R&D to 6.9% of rev (-70 bps YoY), supporting EBIT margin recovery to 9.2% (FY27E) and 17.2% (FY31E).",
    "■ **Disciplined Credit Scaling & Clean Accounting Ring-Fence:** Mercado Crédito grew 62% YoY to $17.88B gross (cards 47.3%) with stable 7.0% 15–90d NPLs and 20.1% NIMAL (Q3'26 8-K). Ring-fencing $14.56B restricted Central Bank reserves and $10.82B fintech funding reveals +$5.89B Net Corporate Cash ($8.13B unrestricted liquidity + $136M equity inv. vs. $2.37B IG corporate debt), while cash-settled LTRP holds diluted shares flat at 50.70M (~0% dilution).",
    "■ **Asymmetric Risk-Reward (BUY, $2,050 Target, +33.7%):** Trading at 11.3x FY27E Corporate EV/EBITDA and 21.6x FY27E GAAP EPS ($71.12), our blended target (50% Perp DCF $1,951 at 12.04% WACC / 3.0% g; 20% 8.5x Exit DCF $2,338; 20% 14.5x FY27E EBITDA $1,948; 10% 30x P/E $2,134) yields **$2,050** (Bear $950 / Base $2,050 / Bull $3,400). Key risks: Shopee/Temu/Amazon subsidy wars, credit NPL spikes, and LatAm FX."
]
for b in p1_bullets:
    bp = doc.add_paragraph()
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(1.8); bp.paragraph_format.line_spacing = 1.02
    add_clean_runs(bp, b, base_size=7.7)

# Page 1 Bottom Financial Summary Table (FY24A, FY25A, LTM Q3'26A, FY26E, FY27E, FY28E)
p1_cols = [3, 4, 5, 6, 7, 8]
p1_hdrs = ["Financial & Valuation Summary ($M)", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E"]
corp_ev = ws_comp["F22"].value  # $71,822M
px_now  = ws_dcf["C8"].value    # $1,532.92
p1_rows = [
    ["Net Revenues & Financial Income ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
    ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in p1_cols],
    ["Gross Margin (%) / GAAP EBIT Margin (%)"] + [f"{ws_is.cell(9, c).value*100:.1f}% / {ws_is.cell(18, c).value*100:.1f}%" for c in p1_cols],
    ["Adjusted EBITDA ($M, EBIT + D&A)"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
    ["GAAP Diluted EPS ($)"] + [fmt_d2(ws_is.cell(32, c).value) for c in p1_cols],
    ["MELI Adjusted Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(38, c).value) for c in p1_cols],
    ["P/E Ratio (at $1,532.92)"] + [fmt_x(px_now / ws_is.cell(32, c).value) for c in p1_cols],
    ["Corporate EV / Rev | EV / EBITDA (x)"] + [f"{corp_ev/ws_is.cell(5, c).value:.1f}x | {corp_ev/ws_is.cell(35, c).value:.1f}x" for c in p1_cols],
]
add_styled_table(
    doc, p1_hdrs, p1_rows,
    source="MELI FY2025 10-K (2026-02-25), Q3 2026 10-Q/8-K (2026-11-05), Base Case model [ASSUMPTION]. Corporate EV ($71.8B) excl. restricted reserves & fintech WC.",
    highlight_rows={0, 4, 5}, col_widths=[2.20, 0.76, 0.76, 0.80, 0.76, 0.76, 0.76], font_size=7.2, pad_v=16
)

# =============================================================================
# PAGE 2: TABLE OF CONTENTS
# =============================================================================
p_toc_hdr = add_section_heading(doc, "Table of Contents", level=1)
p_toc_hdr.paragraph_format.page_break_before = True
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
p_toc_note = doc.add_paragraph()
rn = p_toc_note.add_run("Note: Table of Contents updates automatically upon LibreOffice PDF rendering / Word field update.")
rn.italic = True; rn.font.size = Pt(8.5); rn.font.color.rgb = RGB_GREY

# Manual quick navigation summary below TOC field for immediate readability
toc_items = [
    ("Section 1", "Investment Thesis & Key Risks (4 Thesis Pillars & 12 Categorized Risks)"),
    ("Section 2", "Company 101 — Overview, History, Management & Governance, Products, Customers & GTM"),
    ("Section 3", "Industry Overview, Competitive Landscape & Market Opportunity (TAM)"),
    ("Section 4", "Financial Analysis, Projection Assumptions & Scenario Analysis (Bear / Base / Bull)"),
    ("Section 5", "Valuation Analysis — WACC, DCF, Sensitivities, Peer Comps & Football Field"),
    ("Appendix A", "Extended Audited Financial Model Schedules (IS, CF & Adjusted FCF, Balance Sheet)"),
    ("Appendix B", "Data Sources & References (Primary SEC Filings & Market Feeds with Hyperlinks)"),
    ("Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Sign-Off)"),
]
add_styled_table(doc, ["Section", "Report Coverage"], toc_items, col_widths=[1.3, 5.5], font_size=8.8)

# =============================================================================
# SECTION 1: INVESTMENT THESIS & RISKS
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "1. Investment Thesis & Key Risks", level=1)

add_section_heading(doc, "1.1 Core Investment Thesis — Why Now?", level=2)
add_para(doc, "MercadoLibre (NASDAQ: MELI) represents a rare opportunity to acquire Latin America's dominant digital commerce and financial services operating system at a cyclical valuation trough. Over the past 12 months, shares de-rated roughly 35% from their $2,342.00 52-week high to $1,532.92 (as of November 27, 2026) as investors extrapolated two transient headwinds: (1) Q3 2026 GAAP EBIT margin compression to 6.3% following deliberate investments in Brazil/Argentina free shipping, +20% QoQ fulfillment capacity ahead of Q4 peak, social affiliate marketing, and record credit card issuance; and (2) macroeconomic risk-off positioning following Brazil's October 25, 2026 presidential run-off.")
add_para(doc, "Our bottom-up analysis of MELI's primary SEC filings (FY2025 10-K, Q1–Q3 2026 10-Qs, Q3 2026 8-K, and 2026 DEF 14A) demonstrates that the market is conflating high-ROI moat widening with structural deterioration. Five quantified pillars underpin our **BUY** rating and **$2,050.00** 12-month Price Target (+33.7%):")

thesis_pillars = [
    "**Pillar 1 — Self-Reinforcing Commerce + Fintech Flywheel at Unmatched Scale:** MELI serves 128M unique active buyers (9M 2026) and 92.9M Fintech MAUs (+29% YoY) across 18 countries, facilitating $63.7B in 9M 2026 GMV and $296.9B in TPV. Crucially, Ecosystemic Users (shopping + banking) grew +33% YoY in Q3 2026—faster than any other cohort—generating 70% higher GMV, 90% higher TPV, and 3–4x the ARPU of single-vertical users (Q3 2026 8-K).",
    "**Pillar 2 — Proprietary Logistics Moat Crossing the Efficiency Inflection:** With ~6.0M sqm of facilities, 79% of fast shipments delivered within 48 hours, and warehouse robotics live in Brazil and Mexico (+70% picking productivity), MELI cut Brazil local-currency shipping cost per unit by 14% since lowering its free shipping threshold to R$19 in June 2025. In September 2026, Brazil R$19–R$79 free shipments achieved positive variable contribution margin for the first time while sustaining +45% YoY unit growth for five straight quarters (Q3 2026 Earnings Call).",
    "**Pillar 3 — Margin Inflection Powered by Mercado Ads (+58% YoY) & AI Leverage:** We project FY2026E to mark the consolidated GAAP EBIT margin trough at 6.7%, recovering to 9.2% in FY2027E and 17.2% by FY2031E `[ASSUMPTION]`. Two structural tailwinds accelerate this inflection: (i) high-margin Mercado Ads (+58% YoY USD in Q3 2026, scaling off-platform with Netflix and TikTok toward 4%+ of GMV) and (ii) AI-driven engineering productivity, which already reduced Product & Technology Development from 12.1% of revenue (FY23A) to 6.9% (Q3 2026) even after +$100M YoY in incremental AI spend.",
    "**Pillar 4 — Credit Card J-Curve Seasoning with Resilient Asset Quality:** Mercado Crédito expanded 62% YoY to $17.88B gross ($8.47B credit cards, 47.3% mix). While upfront CECL provisioning weighed ~$450M on LTM EBIT, 2021–2024 card cohorts are already NIMAL-positive, consolidated NIMAL held at 20.1%, and 15–90 day NPLs remained stable at 7.0% despite broader Brazilian and Argentine consumer credit stress (Q3 2026 8-K).",
    "**Pillar 5 — Fortress Corporate Balance Sheet & Zero Share Dilution:** Properly ring-fencing $14.56B of Central Bank restricted customer reserves and $10.82B of fintech credit funding reveals +$5.89B in Net Corporate Cash ($8.13B unrestricted corporate liquidity + $136M equity securities vs. $2.37B investment-grade corporate debt). Because MELI's Long-Term Retention Program (LTRP) is cash-settled and fully expensed in GAAP EBIT, diluted share count has remained flat at 50.70M since 2024—allowing EBIT recovery to translate 1-for-1 into >40% FY26E–FY29E GAAP EPS compounding."
]
for tp in thesis_pillars:
    add_para(doc, tp, bullet=True, space_after=4)

add_chart(doc, "chart_10_gross_and_ebit_margin_inflection.png",
          "Figure 2 - MELI Margin Inflection: FY2026E Reinvestment Trough & Multi-Year Recovery (FY23A–FY31E)",
          "MELI FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")

# =============================================================================
# SECTION 2 & 3: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "2. Company 101 — Business, History, Management & Operations", level=1)

# Parse Task 1 Markdown into sections cleanly (verbatim prose preservation!)
t1_text = T1_PATH.read_text(encoding="utf-8")
sections_t1 = re.split(r"\n## (\d+\..*?)\n", t1_text)
# sections_t1[0] is header/TOC; pairs of (heading, body) follow
t1_map = {}
for i in range(1, len(sections_t1), 2):
    sec_title = sections_t1[i].strip()
    sec_body  = sections_t1[i+1].strip() if i+1 < len(sections_t1) else ""
    sec_num   = int(sec_title.split(".")[0])
    t1_map[sec_num] = (sec_title, sec_body)

def render_md_body(doc, body_text):
    """Convert markdown prose, ### subheaders, bullets, and pipe tables into native Word styles."""
    lines = body_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1; continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=3)
            i += 1; continue
        # Pipe table detection
        if line.startswith("|") and i + 1 < len(lines) and lines[i+1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, trows, font_size=7.8)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_para(doc, txt, bullet=True, space_after=3.5)
            i += 1; continue
        add_para(doc, line, space_after=4.5)
        i += 1

# Embed Task 1 Sections 1..5 under Section 2 (Company 101) with inline charts!
for num, chart_hook in [
    (1, ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Product & Business Vertical: Commerce vs. Fintech (FY23A–FY31E)", "MELI FY2025 10-K Note 10, Q3 2026 10-Q Note 6, Base Case [ASSUMPTION].")),
    (2, ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geographic Segment: Brazil, Mexico, Argentina & Other (FY23A–FY31E)", "MELI FY2025 10-K Note 10, Q3 2026 10-Q Note 6, Base Case [ASSUMPTION].")),
    (3, None),
    (4, ("chart_06_gmv_and_take_rate.png", "Figure 5 - Gross Merchandise Volume (GMV) & Implied Commerce Take Rate (FY23A–FY31E)", "MELI FY2025 10-K, Q3 2026 8-K, internal Base Case [ASSUMPTION].")),
    (5, ("chart_07_tpv_and_fintech_scale.png", "Figure 6 - Mercado Pago TPV Trajectory & Ecosystem User Scale", "MELI FY2025 10-K, Q3 2026 8-K, internal Base Case [ASSUMPTION].")),
]:
    st, sb = t1_map[num]
    add_section_heading(doc, f"2.{num} {st.split('. ', 1)[1].title()}", level=2)
    render_md_body(doc, sb)
    if chart_hook:
        add_chart(doc, *chart_hook)

# Embed Credit Portfolio Chart right after Products/Customers
add_chart(doc, "chart_08_credit_portfolio_composition.png",
          "Figure 7 - Mercado Crédito Gross Portfolio Composition: Shift Toward Credit Cards (FY24A–Q3'26A)",
          "MELI FY2025 10-K Note 5 & Q3 2026 10-Q Note 4 (filed 2026-11-05).")

# Section 3: Industry Overview, Competitive Landscape, TAM & Risk Assessment (Task 1 Sections 6..9)
doc.add_page_break()
add_section_heading(doc, "3. Industry Overview, Competitive Landscape, TAM & Risks", level=1)
for idx_s, num in enumerate([6, 7, 8, 9], start=1):
    st, sb = t1_map[num]
    add_section_heading(doc, f"3.{idx_s} {st.split('. ', 1)[1].title()}", level=2)
    render_md_body(doc, sb)
    if num == 6:
        add_chart(doc, "chart_05_segment_direct_contribution.png",
                  "Figure 8 - Geographic Direct Contribution & Margin Divergence (9M 2025 vs. 9M 2026)",
                  "MELI Q3 2026 Form 10-Q Note 6 & MD&A (filed 2026-11-05).")

# =============================================================================
# SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "4. Financial Analysis, Projections & Scenario Analysis", level=1)

add_section_heading(doc, "4.1 Historical Financial Performance (FY2023A–LTM Q3 2026A)", level=2)
add_para(doc, "MercadoLibre's audited historical track record demonstrates extraordinary top-line durability across divergent macroeconomic regimes. Consolidated net revenues and financial income expanded from $15,107M in recast FY2023 to $20,777M in FY2024 (+37.5% YoY), $28,893M in FY2025 (+39.1% YoY), and $38,523M on an LTM Q3 2026 basis (+33.3% vs. FY2025, with 9M 2026 revenue up +47.8% YoY to $29,764M). Commerce revenues reached $21,749M LTM (56.5% mix) led by 3P marketplace fees, logistics services, Mercado Ads, and fast-scaling 1P retail ($5,316M LTM), while Fintech revenues reached $16,774M LTM (43.5% mix) powered by Credit Revenues ($8,561M LTM) and Acquiring/Financial Income ($8,144M LTM).")
add_para(doc, "Profitability peaked on a percentage-margin basis in recast FY2023 (14.6% GAAP EBIT margin) and remained robust in FY2024 (12.7%, $2,631M EBIT) and FY2025 (11.1%, $3,201M EBIT), before compressing to 7.4% LTM Q3 2026 ($2,859M EBIT; 6.3% in Q3 2026) due to three deliberate, quantified investments: (1) Gross Margin declined from 50.2% (FY23A) to 42.0% (LTM Q3'26A) as 1P retail mix expanded and free shipping/fulfillment capacity surged +20% QoQ in Q3 2026; (2) CECL Provisions for Doubtful Accounts rose from 7.0% of revenue (FY23A) to 12.6% (LTM Q3'26A, $4,845M) due to Day-1 front-loaded provisioning on $8.47B of credit cards; and (3) Sales & Marketing stepped up to 11.4% of revenue LTM to build a 12M+ Brazil affiliate network. Offsetting these investments, Product & Technology Development scaled down nearly 500 bps from 12.1% (FY23A) to 7.2% (LTM Q3'26A) and G&A leveraged down 160 bps from 5.1% to 3.5%.")

add_chart(doc, "chart_02_revenue_and_growth.png",
          "Figure 9 - Consolidated Net Revenues & YoY Growth Trajectory (FY2023A–FY2031E)",
          "MELI FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")

# Revenue Disaggregation Table from Revenue Model tab
rev_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
rev_hdrs = ["Revenue Disaggregation ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
rev_rows = [
    ["Commerce Services (3P/Ship/Ads)"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
    ["Commerce Product Sales (1P)"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
    ["**Total Commerce Revenues**"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
    ["Financial Services & Income"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_cols],
    ["Credit Revenues"] + [fmt_m(ws_rev.cell(15, c).value) for c in rev_cols],
    ["Fintech Product Sales (mPOS)"] + [fmt_m(ws_rev.cell(17, c).value) for c in rev_cols],
    ["**Total Fintech Revenues**"] + [fmt_m(ws_rev.cell(19, c).value) for c in rev_cols],
    ["**Total Net Revenues & Fin. Inc.**"] + [fmt_m(ws_rev.cell(22, c).value) for c in rev_cols],
    ["Brazil"] + [fmt_m(ws_rev.cell(26, c).value) for c in rev_cols],
    ["Mexico"] + [fmt_m(ws_rev.cell(28, c).value) for c in rev_cols],
    ["Argentina"] + [fmt_m(ws_rev.cell(30, c).value) for c in rev_cols],
    ["Other Countries"] + [fmt_m(ws_rev.cell(32, c).value) for c in rev_cols],
]
add_styled_table(
    doc, rev_hdrs, rev_rows,
    caption="Table 1 - Revenue Disaggregation by Business Vertical & Geography ($M, Base Case)",
    source="MELI_Financial_Model_2026-11-28.xlsx (`Revenue Model` tab); Historicals per FY25 10-K & Q3'26 10-Q; Forecasts [ASSUMPTION].",
    highlight_rows={2, 6, 7}, col_widths=[1.75] + [0.505]*10, font_size=7.0
)

add_section_heading(doc, "4.2 Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
add_para(doc, "Our 5-year forward operating forecast (anchored to 9M 2026A actuals + Q4 2026E seasonal peak for FY2026E = $41,978M, +45.3% YoY) models a disciplined deceleration in top-line growth paired with steady margin normalization across five core operating levers:")
assump_bullets = [
    "**Top-Line Deceleration (18.3% FY26E–FY31E Base CAGR):** Consolidated revenue scales from $41.98B (FY26E) to $53.36B (FY27E, +27.1%), $64.76B (FY28E, +21.4%), $75.97B (FY29E, +17.3%), $86.81B (FY30E, +14.3%), and $97.15B (FY31E, +11.9%) `[ASSUMPTION]`. Commerce Services (+41.5% FY26E moderating to +12.5% FY31E) is supported by high-margin Mercado Ads scaling toward >4% of GMV, while Credit Revenues (+60.0% FY26E moderating to +11.5% FY31E) taper deliberately to preserve credit quality.",
    "**Gross Margin Inflection (41.6% FY26E Trough → 45.8% FY31E):** Gross margin troughs in FY2026E (+420 bps recovery over five years `[ASSUMPTION]`) as Brazil R$19–R$79 shipments leverage fulfillment fixed costs, warehouse robotics lifts picking productivity (+70%), and Ads revenue (+75%+ gross margin) offsets 1P retail dilution.",
    "**Operating Expense Leverage (-620 bps Combined OpEx Ratio Improvement):** Product & Technology scales from 7.1% (FY26E) to 6.0% (FY31E) via AI developer productivity; Sales & Marketing moderates from 11.5% to 9.9% via brand co-funding of the affiliate program; CECL Provisions peak at 12.8% (FY26E) and normalize to 9.9% (FY31E) as 2024–2026 credit card cohorts season; G&A scales from 3.5% to 2.8% `[ASSUMPTION]`.",
    "**Capital Intensity & Fintech Credit-Book Cash Flow Separation:** CapEx moderates from 4.3% of revenue (FY26E, $1,805M) to 2.9% ($2,817M by FY31E) as major fulfillment hubs reach steady-state utilization. Crucially, our Cash Flow Statement reconciles GAAP CFO ($15.8B FY26E → $29.6B FY31E, inflated by customer deposit growth) cleanly down to **MELI Adjusted Free Cash Flow** ($2,024M FY26E → $3,588M FY27E → $13,118M FY31E) after deducting restricted Central Bank reserve increases, CapEx, and net equity capital injected into Mercado Crédito."
]
for ab in assump_bullets:
    add_para(doc, ab, bullet=True, space_after=4)

add_chart(doc, "chart_11_opex_operating_leverage.png",
          "Figure 10 - Operating Expense Leverage Drivers (% of Consolidated Revenue, FY23A–FY31E)",
          "MELI FY2025 10-K, Q3 2026 10-Q, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_09_nimal_and_provisions_jcurve.png",
          "Figure 11 - Credit Card J-Curve: Consolidated NIMAL vs. CECL Provisions (% of Revenue)",
          "MELI FY2025 10-K, Q3 2026 10-Q/8-K, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_12_gaap_cfo_vs_adjusted_fcf.png",
          "Figure 12 - Accounting Separation: GAAP Operating Cash Flow vs. MELI Adjusted Free Cash Flow",
          "MELI FY2025 10-K, Q3 2026 8-K Adjusted FCF reconciliation, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_13_balance_sheet_liquidity_debt_separation.png",
          "Figure 13 - Q3 2026 Balance Sheet Separation: Corporate Liquidity & Debt vs. Fintech Ring-Fence",
          "MELI Q3 2026 Form 10-Q Notes 3, 4, 7 & Q3 2026 8-K Net Debt table (as of Sep 30, 2026).")

add_section_heading(doc, "4.3 Scenario Analysis (Bear / Base / Bull)", level=2)
add_para(doc, "All operating statements and our DCF valuation are dynamically linked to a single workbook-wide `Case` selector (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`), with Balance Sheet checks equal to `$0.00` across all periods in all three cases:")

scen_hdrs = ["Scenario Metric", "Bear Case (Case=1 | 20%)", "Base Case (Case=2 | 60%)", "Bull Case (Case=3 | 20%)"]
scen_rows = [
    ["FY2026E–FY2031E Revenue CAGR", "12.5%", "18.3%", "22.9%"],
    ["FY2027E Revenue ($M)", f"${SUMMARY['Bear']['revs']['FY2027E']:,.0f}", f"${SUMMARY['Base']['revs']['FY2027E']:,.0f}", f"${SUMMARY['Bull']['revs']['FY2027E']:,.0f}"],
    ["FY2031E Revenue ($M)", f"${SUMMARY['Bear']['revs']['FY2031E']:,.0f}", f"${SUMMARY['Base']['revs']['FY2031E']:,.0f}", f"${SUMMARY['Bull']['revs']['FY2031E']:,.0f}"],
    ["FY2026E / FY2031E GAAP EBIT Margin", "5.4% → 10.5%", "6.7% → 17.2%", "7.8% → 22.5%"],
    ["FY2027E / FY2031E GAAP Diluted EPS", "$39.76 → $114.49", "$71.12 → $256.14", "$99.58 → $418.91"],
    ["FY2031E MELI Adjusted FCF ($M)", f"${SUMMARY['Bear']['adj_fcf']['FY2031E']:,.0f}", f"${SUMMARY['Base']['adj_fcf']['FY2031E']:,.0f}", f"${SUMMARY['Bull']['adj_fcf']['FY2031E']:,.0f}"],
    ["Terminal Growth (g) / Exit EV/EBITDA", "2.50% / 7.0x", "3.00% / 8.5x", "3.50% / 10.5x"],
    ["Implied Perpetuity DCF Share Price", f"${SUMMARY['Bear']['dcf_perp_px']:,.2f}", f"${SUMMARY['Base']['dcf_perp_px']:,.2f}", f"${SUMMARY['Bull']['dcf_perp_px']:,.2f}"],
    ["**Blended 12M Target Price ($/sh)**", "**$950.00 (-38.0%)**", "**$2,050.00 (+33.7%)**", "**$3,400.00 (+121.8%)**"],
]
add_styled_table(
    doc, scen_hdrs, scen_rows,
    caption="Table 2 - Bear / Base / Bull Scenario Operating & Valuation Comparison",
    source="MELI_Financial_Model_2026-11-28.xlsx (`Scenarios`, `DCF`, `Valuation Summary` toggled via Case 1/2/3) [ASSUMPTION].",
    highlight_rows={8}, col_widths=[2.3, 1.5, 1.5, 1.5], font_size=8.2
)
add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png",
          "Figure 14 - Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories (FY26E–FY31E)",
          "MELI_Financial_Model_2026-11-28.xlsx (`Scenarios` tab) [ASSUMPTION].")
add_chart(doc, "chart_15_eps_compounding_zero_dilution.png",
          "Figure 15 - GAAP Diluted EPS Compounding Amplified by Zero Share Dilution (50.70M Flat Shares)",
          "MELI FY2025 10-K, Q3 2026 10-Q, internal financial model [ASSUMPTION].")

# =============================================================================
# SECTION 5: VALUATION ANALYSIS
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "5. Valuation Analysis & Price Target Reconciliation", level=1)

# Pull analytical prose from Task 3 Valuation Analysis markdown (sections 2..7) + Excel tables + priority charts!
t3_text = T3_PATH.read_text(encoding="utf-8")
sections_t3 = re.split(r"\n## (\d+\..*?)\n", t3_text)
t3_map = {}
for i in range(1, len(sections_t3), 2):
    sec_title = sections_t3[i].strip()
    sec_body  = sections_t3[i+1].strip() if i+1 < len(sections_t3) else ""
    t3_map[int(sec_title.split(".")[0])] = (sec_title, sec_body)

for idx_v, num in enumerate([2, 3, 4, 5, 6, 7], start=1):
    st, sb = t3_map[num]
    add_section_heading(doc, f"5.{idx_v} {st.split('. ', 1)[1].title()}", level=2)
    render_md_body(doc, sb)
    if num == 4:
        add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
                  "Figure 16 - Base Case DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. Terminal Growth (g)",
                  "MELI_Financial_Model_2026-11-28.xlsx (`DCF` tab live SUMPRODUCT sensitivity grid). Center cell = $1,951.09.")
    elif num == 5:
        add_chart(doc, "chart_16_peer_comps_growth_vs_multiple.png",
                  "Figure 17 - Global E-Commerce & LatAm Fintech Comparable Companies Benchmarking",
                  "Yahoo Finance as of 2026-11-27 (USD-normalized); MELI Corporate EV & FY27E EPS [ASSUMPTION].")
    elif num == 6:
        add_chart(doc, "chart_32_valuation_football_field.png",
                  "Figure 18 - Valuation Football Field & 12-Month Target Price Reconciliation ($2,050.00)",
                  "MELI_Financial_Model_2026-11-28.xlsx (`Valuation Summary` tab), Yahoo Finance 52W range [ASSUMPTION].")

# =============================================================================
# APPENDIX A: EXTENDED AUDITED FINANCIAL MODEL TABLES (IS, CF, BS)
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "Appendix A: Extended Audited Financial Model Schedules", level=1)

# A.1 Income Statement
is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
is_rows = [
    ["**Net Revenues & Fin. Income**"] + [fmt_m(ws_is.cell(5, c).value) for c in rev_cols],
    ["Cost of Net Rev & Fin. Exp."] + [fmt_m(ws_is.cell(7, c).value) for c in rev_cols],
    ["**Gross Profit**"] + [fmt_m(ws_is.cell(8, c).value) for c in rev_cols],
    ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in rev_cols],
    ["Product & Tech Dev (R&D)"] + [fmt_m(ws_is.cell(11, c).value) for c in rev_cols],
    ["Sales & Marketing"] + [fmt_m(ws_is.cell(12, c).value) for c in rev_cols],
    ["Provision for Doubtful Accts"] + [fmt_m(ws_is.cell(13, c).value) for c in rev_cols],
    ["General & Administrative"] + [fmt_m(ws_is.cell(14, c).value) for c in rev_cols],
    ["**Operating Income (EBIT)**"] + [fmt_m(ws_is.cell(17, c).value) for c in rev_cols],
    ["  EBIT Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in rev_cols],
    ["Other Income / (Exp), net"] + [fmt_m(ws_is.cell(23, c).value) for c in rev_cols],
    ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(24, c).value) for c in rev_cols],
    ["Income Tax Expense"] + [fmt_m(ws_is.cell(25, c).value) for c in rev_cols],
    ["**GAAP Net Income**"] + [fmt_m(ws_is.cell(28, c).value) for c in rev_cols],
    ["**GAAP Diluted EPS ($)**"] + [fmt_d2(ws_is.cell(32, c).value) for c in rev_cols],
    ["Adjusted EBITDA (EBIT+D&A)"] + [fmt_m(ws_is.cell(35, c).value) for c in rev_cols],
]
add_styled_table(
    doc, is_hdrs, is_rows,
    caption="Table A1 - Consolidated Income Statement (US GAAP, FY2023A–FY2031E Base Case)",
    source="MELI_Financial_Model_2026-11-28.xlsx (`Income Statement` tab); FY23A–LTM Q3'26A per SEC filings; FY26E–FY31E [ASSUMPTION].",
    highlight_rows={0, 2, 8, 13, 14}, col_widths=[1.75] + [0.505]*10, font_size=6.9
)

# A.2 Cash Flow & Adjusted FCF Statement
cf_hdrs = ["Cash Flow & Adj. FCF ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
cf_rows = [
    ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in rev_cols],
    ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in rev_cols],
    ["Working Cap & Other Ops"] + [fmt_m((ws_cf.cell(8, c).value or 0)+(ws_cf.cell(10, c).value or 0)) for c in rev_cols],
    ["Chg in Funds Payable to Cust."] + [fmt_m(ws_cf.cell(9, c).value) for c in rev_cols],
    ["**GAAP Operating Cash Flow**"] + [fmt_m(ws_cf.cell(11, c).value) for c in rev_cols],
    ["Capital Expenditures"] + [fmt_m(ws_cf.cell(16, c).value) for c in rev_cols],
    ["Net Loans Rec. Additions"] + [fmt_m(ws_cf.cell(14, c).value) for c in rev_cols],
    ["Net Investing CF (CFI)"] + [fmt_m(ws_cf.cell(18, c).value) for c in rev_cols],
    ["Fintech Funding Debt Proceeds"] + [fmt_m(ws_cf.cell(20, c).value) for c in rev_cols],
    ["Corporate Debt Proceeds"] + [fmt_m(ws_cf.cell(22, c).value) for c in rev_cols],
    ["Net Financing CF (CFF)"] + [fmt_m(ws_cf.cell(24, c).value) for c in rev_cols],
    ["Less: Restricted Cash Incr."] + [fmt_m(ws_cf.cell(33, c).value) for c in rev_cols],
    ["**MELI Adjusted FCF ($M)**"] + [fmt_m(ws_cf.cell(38, c).value) for c in rev_cols],
    ["  Adjusted FCF Margin (%)"] + [fmt_p(ws_cf.cell(39, c).value) for c in rev_cols],
    ["Ending Unrestricted Cash"] + [fmt_m(ws_cf.cell(29, c).value) for c in rev_cols],
]
add_styled_table(
    doc, cf_hdrs, cf_rows,
    caption="Table A2 - Consolidated Cash Flow Statement & MELI Adjusted FCF Reconciliation ($M, Base Case)",
    source="MELI_Financial_Model_2026-11-28.xlsx (`Cash Flow Statement` tab); Cash Tie-Out Check = $0.00 every period.",
    highlight_rows={4, 12}, col_widths=[1.75] + [0.505]*10, font_size=6.9
)

# A.3 Balance Sheet Summary
bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
bs_rows = [
    ["Unrestricted Cash & Equiv."] + [fmt_m(ws_bs.cell(6, c).value) for c in rev_cols],
    ["Restricted Cash (CB Reserves)"] + [fmt_m(ws_bs.cell(7, c).value) for c in rev_cols],
    ["Short-Term Investments"] + [fmt_m(ws_bs.cell(8, c).value) for c in rev_cols],
    ["Loans Receivable, net (C+NC)"] + [fmt_m((ws_bs.cell(10, c).value or 0)+(ws_bs.cell(15, c).value or 0)) for c in rev_cols],
    ["Property & Equipment, net"] + [fmt_m(ws_bs.cell(16, c).value) for c in rev_cols],
    ["**Total Assets**"] + [fmt_m(ws_bs.cell(20, c).value) for c in rev_cols],
    ["Funds Payable to Customers"] + [fmt_m(ws_bs.cell(23, c).value) for c in rev_cols],
    ["Operating Lease Liab. (ASC842)"] + [fmt_m(ws_bs.cell(25, c).value) for c in rev_cols],
    ["**Corporate Debt (Notes+FinLse)**"] + [fmt_m(ws_bs.cell(28, c).value) for c in rev_cols],
    ["Fintech Funding Debt"] + [fmt_m(ws_bs.cell(29, c).value) for c in rev_cols],
    ["Total Liabilities"] + [fmt_m(ws_bs.cell(31, c).value) for c in rev_cols],
    ["**Total Shareholders' Equity**"] + [fmt_m(ws_bs.cell(37, c).value) for c in rev_cols],
    ["Balance Sheet Check (= 0.00)"] + [fmt_d2(ws_bs.cell(39, c).value) for c in rev_cols],
    ["**Net Corporate Cash / (Debt)**"] + [fmt_m(ws_bs.cell(43, c).value) for c in rev_cols],
]
add_styled_table(
    doc, bs_hdrs, bs_rows,
    caption="Table A3 - Consolidated Balance Sheet Highlights & Corporate Liquidity Separation ($M, Base Case)",
    source="MELI_Financial_Model_2026-11-28.xlsx (`Balance Sheet` tab); Balance Check = $0.00 in all periods & scenarios.",
    highlight_rows={5, 8, 11, 13}, col_widths=[1.75] + [0.505]*10, font_size=6.9
)

# =============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# =============================================================================
doc.add_page_break()
add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
add_para(doc, "All historical financial metrics, segment disclosures, debt footnotes, executive biographies, and governance facts in this report are sourced directly from MercadoLibre, Inc.'s primary SEC filings (CIK 0001099590) and verified public market feeds:")

sources_list = [
    ("SEC Form 10-Q (Q3 2026, Period Ended Sep 30, 2026) — Filed 2026-11-05", "https://www.sec.gov/Archives/edgar/data/1099590/000109959026000029/meli-20260930.htm"),
    ("SEC Form 8-K & Exhibit 99.1 (Q3 2026 Shareholder Letter & Non-GAAP Reconciliations) — Filed 2026-11-04", "https://www.sec.gov/Archives/edgar/data/1099590/000109959026000027/meli-20260930xex991.htm"),
    ("SEC Form 10-K (FY2025 Annual Report, Period Ended Dec 31, 2025) — Filed 2026-02-25", "https://www.sec.gov/Archives/edgar/data/1099590/000109959026000006/meli-20251231.htm"),
    ("SEC Form 8-K & Exhibit 99.1 (Q4 & FY2025 Shareholder Letter) — Filed 2026-02-24", "https://www.sec.gov/Archives/edgar/data/1099590/000109959026000003/meli-20260224xex991.htm"),
    ("SEC Schedule 14A (2026 Definitive Proxy Statement / DEF 14A) — Filed 2026-04-23", "https://www.sec.gov/Archives/edgar/data/1099590/000109959026000010/meli-20260423.htm"),
    ("SEC Form 10-K (FY2024 Annual Report, FY2023 Balance Sheet) — Filed 2025-02-21", "https://www.sec.gov/Archives/edgar/data/1099590/000109959025000007/meli-20241231.htm"),
    ("MercadoLibre Investor Relations — Q3 2026 Financial Results Release (2026-11-04)", "https://news.mercadolibre.com/en/financial-results-3erd-quarter-2026"),
    ("The Motley Fool — MercadoLibre (MELI) Q3 2026 Earnings Call Transcript (2026-11-05)", "https://www.fool.com/earnings/call-transcripts/2026/11/05/mercadolibre-meli-q3-2026-earnings-call-transcript/"),
    ("Yahoo Finance — MELI & Peer Market Quotes, 2Y Price History, Beta & US 10Y Treasury (^TNX) (Close 2026-11-27)", "https://finance.yahoo.com/quote/MELI"),
    ("Worldef / ECDB — Latin America E-Commerce Market Sizing Reports (2025–2026)", "https://worldef.com/2026/09/01/latin-america-ecommerce-market-215-bln-2026/"),
]
for lbl, url in sources_list:
    sp = doc.add_paragraph(style="List Bullet")
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)
    add_hyperlink(sp, lbl, url)

# =============================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# =============================================================================
add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)

disclaimers = [
    "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is intended solely for internal analytical review and must not be published, distributed externally, or relied upon as a final institutional research publication.",
    "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, an offer to sell, or a solicitation of an offer to buy any security or financial instrument. Any investment decision involves substantial risk, including loss of principal, particularly in emerging-market equities subject to foreign exchange, sovereign credit, interest rate, and political volatility.",
    "**Data Integrity, GAAP vs. Non-GAAP & Assumption Disclosure:** Historical financial data herein are extracted from MercadoLibre, Inc.'s primary SEC filings as cited in Appendix B. GAAP metrics (Net Revenues, Operating Income, Net Income, Diluted EPS, GAAP Operating Cash Flow) and Non-GAAP metrics (Adjusted EBITDA, Adjusted Free Cash Flow, Net Debt, FX-Neutral Growth) are explicitly separated and reconciled. All forward-looking financial projections, scenario weights, discount rates (WACC, Beta, LatAm Country Risk Premium), terminal growth rates, and valuation multiples represent illustrative draft analyst assumptions tagged `[ASSUMPTION]` and are subject to human analyst verification and revision.",
    "**Standardized Rating System:** Buy = 12-month expected total return >= +15.0%; Hold = 12-month expected total return between -10.0% and +15.0%; Sell = 12-month expected total return <= -10.0%.",
]
for disc in disclaimers:
    add_para(doc, disc, space_after=5, size=8.8)

# Analyst Sign-Off Block
sign_rows = [
    ["Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"],
    ["Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]"],
    ["Draft Completion Date:", "2026-11-28"],
    ["Document Status:", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"],
    ["Linked Audited Model:", "research/companies/MELI/models/MELI_Financial_Model_2026-11-28.xlsx"],
]
add_styled_table(doc, ["Review Field", "Status / Attribution"], sign_rows, col_widths=[2.2, 4.6], font_size=8.5)

OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
