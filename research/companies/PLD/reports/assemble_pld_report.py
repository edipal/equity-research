#!/usr/bin/env python3
"""
Task 5 — Programmatic DOCX Report Assembly for Prologis, Inc. (NYSE: PLD)
Reads cached values from LibreOffice-recalculated PLD_Financial_Model_2026-11-28.xlsx (data_only=True),
reuses Task 1 Company Research prose verbatim (converted cleanly to native Word styles),
embeds all 16 300-DPI PNG charts (<= 6.0" width), adds clickable hyperlinks, Word TOC & page numbers,
and appends mandatory Data Sources & Disclosures/Important Disclaimers appendices.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/PLD")
MODEL_PATH = ROOT / "models" / "PLD_Financial_Model_2026-11-28.xlsx"
TASK1_MD   = ROOT / "reports" / "PLD_Research_Document_2026-11-28.md"
TASK3_MD   = ROOT / "reports" / "PLD_Valuation_Analysis_2026-11-28.md"
CHART_DIR  = ROOT / "reports" / "charts"
OUT_DOCX   = ROOT / "reports" / "PLD_Initiation_Report_2026-11-28.docx"

# Institutional Palette
HEX_NAVY   = "1F4E79"
HEX_LTBLUE = "D9E1F2"
HEX_MEDBLU = "BDD7EE"
HEX_GREY   = "F2F2F2"
HEX_DRAFT  = "FCE4D6"
HEX_RED    = "9C0006"

RGB_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK  = RGBColor(0x1A, 0x1A, 0x1A)
RGB_SLATE = RGBColor(0x59, 0x59, 0x59)
RGB_RED   = RGBColor(0x9C, 0x00, 0x06)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Load recalculated Excel model (cached values)
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_sc   = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]

CUR_PX   = float(ws_wacc["B6"].value)
DIL_SH   = float(ws_wacc["B7"].value)
MKT_CAP  = float(ws_wacc["B8"].value) / 1000.0
EV_CONS  = float(ws_comp["G14"].value) / 1000.0
TGT_PX   = float(ws_val["B27"].value)
UPSIDE   = float(ws_val["B29"].value) * 100.0
DIV_YLD  = float(ws_val["B30"].value) * 100.0
TOT_RET  = float(ws_val["B31"].value) * 100.0
RATING   = str(ws_val["B32"].value)
WACC_PCT = float(ws_wacc["B24"].value) * 100.0
DCF_PERP = float(ws_dcf["B39"].value)
DCF_EXIT = float(ws_dcf["C39"].value)
PFFO_TGT = float(ws_comp["G26"].value)
EVEB_TGT = float(ws_comp["G28"].value)
NAV_BASE = float(ws_val["C14"].value)
BEAR_PX  = float(ws_val["B24"].value)
BASE_PX  = float(ws_val["C24"].value)
BULL_PX  = float(ws_val["D24"].value)
PROB_EV  = float(ws_sc["F38"].value)

# ==============================================================================
# python-docx XML Helpers
# ==============================================================================
def set_cell_bg(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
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
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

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

def add_styled_runs(p, text: str, base_size=9.5, base_color=RGB_DARK):
    """Parse markdown **bold** and *italic* and `code` cleanly so ZERO raw tokens remain."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    # Add bottom navy accent border
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    return p

def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    return p

def add_h3(doc, text: str):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)
    return p

def add_body(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p

def add_bullet(doc, text: str, symbol="•", size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(f"{symbol} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.bold = True
    r0.font.color.rgb = RGB_NAVY
    add_styled_runs(p, text, base_size=size)
    return p

fig_counter = 0
def add_chart(doc, fname: str, title: str, source: str, width_in=6.0):
    global fig_counter
    fig_counter += 1
    img_path = CHART_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r = cap_p.add_run(f"Figure {fig_counter} — {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = RGB_SLATE

table_counter = 0
def add_data_table(doc, caption: str, headers: list[str], rows: list[list[str]], source: str,
                   highlight_rows: set[int] = None, col_widths: list[float] = None, font_size=8.0, cell_pad=35):
    global table_counter
    table_counter += 1
    highlight_rows = highlight_rows or set()

    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(3 if cell_pad < 30 else 6)
    cap_p.paragraph_format.space_after = Pt(1.5 if cell_pad < 30 else 2)
    cap_p.paragraph_format.keep_with_next = True
    r = cap_p.add_run(f"Table {table_counter} — {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.0 if cell_pad < 30 else 9.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        c = hdr_cells[j]
        set_cell_bg(c, HEX_NAVY)
        set_cell_margins(c, top=cell_pad + 5, bottom=cell_pad + 5, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(htxt)
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.bold = True
        run.font.color.rgb = RGB_WHITE

    for i, rvals in enumerate(rows):
        row_cells = tbl.rows[i + 1].cells
        is_hl = i in highlight_rows
        bg = HEX_MEDBLU if is_hl else (HEX_GREY if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            c = row_cells[j]
            set_cell_bg(c, bg)
            set_cell_margins(c, top=cell_pad, bottom=cell_pad, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.font.name = "Calibri"
            run.font.size = Pt(font_size)
            run.font.bold = is_hl or (j == 0 and str(val).startswith("Total"))
            run.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(2)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = RGB_SLATE

def fmt_num(v, mode="curr"):
    if v is None or v == "N/D":
        return "N/D"
    if isinstance(v, str):
        return v
    if mode == "curr":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if mode == "int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if mode == "ps":
        return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"
    if mode == "pct":
        return f"{v*100:.1f}%"
    if mode == "pct2":
        return f"{v*100:.2f}%"
    if mode == "mult":
        return f"{v:.1f}x"
    return f"{v:.2f}"

# ==============================================================================
# INITIALIZE DOCUMENT & GLOBAL PAGE SETUP (0.75" Margins -> 7.0" Text Width, Charts <= 6.0")
# ==============================================================================
doc = docx.Document()
section = doc.sections[0]
section.page_width = Inches(8.5)
section.page_height = Inches(11.0)
section.top_margin = Inches(0.65)
section.bottom_margin = Inches(0.65)
section.left_margin = Inches(0.75)
section.right_margin = Inches(0.75)
section.different_first_page_header_footer = True

# Normal style default Calibri
style_norm = doc.styles["Normal"]
style_norm.font.name = "Calibri"
style_norm.font.size = Pt(9.5)

# Running Header (pages 2+)
hdr = section.header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("PROLOGIS, INC. (NYSE: PLD) | INITIATING COVERAGE — HOLD | $134.00 TARGET | DRAFT — INTERNAL REVIEW ONLY")
hr.font.name = "Calibri"
hr.font.size = Pt(8.0)
hr.font.color.rgb = RGB_SLATE

# Running Footer (pages 2+ AND page 1)
for ftr in (section.footer, section.first_page_footer):
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.0)
    r1.font.color.rgb = RGB_SLATE
    r_pg = fp.add_run()
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(8.0)
    add_field(r_pg, "PAGE")
    r2 = fp.add_run(" of ")
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.0)
    r2.font.color.rgb = RGB_SLATE
    r_num = fp.add_run()
    r_num.font.name = "Calibri"
    r_num.font.size = Pt(8.0)
    add_field(r_num, "NUMPAGES")

# ==============================================================================
# PAGE 1: INITIATING COVERAGE TEARSHEET (ALL METRICS PULLED LIVE FROM EXCEL)
# ==============================================================================
# Draft Compliance Banner
draft_tbl = doc.add_table(rows=1, cols=1)
draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
dc = draft_tbl.rows[0].cells[0]
set_cell_bg(dc, HEX_DRAFT)
set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
dp = dc.paragraphs[0]
dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
dr.font.name = "Calibri"
dr.font.size = Pt(9.0)
dr.font.bold = True
dr.font.color.rgb = RGB_RED

# Main Navy Header Banner
hdr_tbl = doc.add_table(rows=1, cols=2)
hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
cL, cR = hdr_tbl.rows[0].cells
set_cell_bg(cL, HEX_NAVY)
set_cell_bg(cR, HEX_NAVY)
set_cell_margins(cL, top=40, bottom=40, left=80, right=50)
set_cell_margins(cR, top=40, bottom=40, left=50, right=80)
cL.width = Inches(4.7)
cR.width = Inches(2.3)

pL = cL.paragraphs[0]
pL.paragraph_format.space_after = Pt(1)
r_ic = pL.add_run("INITIATING COVERAGE\n")
r_ic.font.name = "Calibri"; r_ic.font.size = Pt(10); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_co = pL.add_run("Prologis, Inc. (NYSE: PLD)")
r_co.font.name = "Calibri"; r_co.font.size = Pt(14); r_co.font.bold = True; r_co.font.color.rgb = RGB_WHITE

pR = cR.paragraphs[0]
pR.alignment = WD_ALIGN_PARAGRAPH.RIGHT
r_dt = pR.add_run("November 28, 2026\nReal Estate / Global Logistics REIT\nUSD | FYE Dec 31")
r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.5); r_dt.font.color.rgb = RGB_WHITE

# Top Split Grid: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(2)
sp_r = sp.add_run(); sp_r.font.size = Pt(2)
top_tbl = doc.add_table(rows=1, cols=2)
top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tcL, tcR = top_tbl.rows[0].cells
tcL.width = Inches(2.55)
tcR.width = Inches(4.45)
set_cell_bg(tcL, HEX_GREY)
set_cell_margins(tcL, top=28, bottom=28, left=60, right=60)
set_cell_margins(tcR, top=12, bottom=12, left=60, right=15)

# Left box contents
box_lines = [
    ("Rating:", f"{RATING}  (Hold: -10% to +15%)"),
    ("Price (Nov 27, 2026):", f"${CUR_PX:.2f}"),
    ("12M Price Target:", f"${TGT_PX:.2f} ({UPSIDE:+.1f}%)"),
    ("Forward Div. Yield:", f"{DIV_YLD:.2f}% ($4.28/sh)"),
    ("Expected 12M Total Ret.:", f"{TOT_RET:+.1f}%"),
    ("52-Week Range:", "$122.15 – $152.14"),
    ("Diluted Market Cap:", f"${MKT_CAP:.1f}B"),
    ("Enterprise Value:", f"${EV_CONS:.1f}B"),
    ("Credit Rating:", "A2 (Moody's) / A (S&P)"),
    ("Bear / Base / Bull:", f"${BEAR_PX:.0f} / ${BASE_PX:.0f} / ${BULL_PX:.0f}"),
    ("Target Entry Zone:", "~$115.00 (Asymmetric Buy)"),
]
p_rb = tcL.paragraphs[0]
p_rb.paragraph_format.space_after = Pt(1.5)
r_rh = p_rb.add_run("INVESTMENT SUMMARY\n")
r_rh.font.name = "Calibri"; r_rh.font.size = Pt(8.8); r_rh.font.bold = True; r_rh.font.color.rgb = RGB_NAVY
for k, v in box_lines:
    rk = p_rb.add_run(f"{k} ")
    rk.font.name = "Calibri"; rk.font.size = Pt(7.4); rk.font.bold = True; rk.font.color.rgb = RGB_DARK
    rv = p_rb.add_run(f"{v}\n")
    rv.font.name = "Calibri"; rv.font.size = Pt(7.4)
    rv.font.bold = (k in ("Rating:", "12M Price Target:", "Expected 12M Total Ret.:"))
    rv.font.color.rgb = RGB_NAVY if k in ("Rating:", "12M Price Target:") else RGB_DARK

p_an = tcL.add_paragraph()
p_an.paragraph_format.space_before = Pt(2)
p_an.paragraph_format.space_after = Pt(0)
r_an = p_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: November 28, 2026\nStatus: DRAFT — INTERNAL REVIEW")
r_an.font.name = "Calibri"; r_an.font.size = Pt(7.2); r_an.italic = True; r_an.font.color.rgb = RGB_SLATE

# Right box: Figure 1 Stock Chart
fig_counter = 1
p_c1 = tcR.paragraphs[0]
p_c1.paragraph_format.space_after = Pt(1.5)
rc1 = p_c1.add_run("Figure 1 — Prologis (PLD) 2-Year Share Price Performance vs. S&P 500")
rc1.font.name = "Calibri"; rc1.font.size = Pt(8.3); rc1.font.bold = True; rc1.font.color.rgb = RGB_NAVY
p_img1 = tcR.add_paragraph()
p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_img1.paragraph_format.space_after = Pt(1)
p_img1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))
p_s1 = tcR.add_paragraph()
p_s1.paragraph_format.space_after = Pt(0)
rs1 = p_s1.add_run("Source: Yahoo Finance / NYSE close as of Nov 27, 2026; internal draft model.")
rs1.font.name = "Calibri"; rs1.font.size = Pt(7.0); rs1.italic = True; rs1.font.color.rgb = RGB_SLATE

# Section Bar — Headline Thesis
sp2 = doc.add_paragraph(); sp2.paragraph_format.space_before = Pt(0); sp2.paragraph_format.space_after = Pt(2)
sp2_r = sp2.add_run(); sp2_r.font.size = Pt(2)
bar_tbl = doc.add_table(rows=1, cols=1)
bc = bar_tbl.rows[0].cells[0]
set_cell_bg(bc, HEX_LTBLUE)
set_cell_margins(bc, top=30, bottom=30, left=75, right=75)
bp = bc.paragraphs[0]
br = bp.add_run("INITIATING COVERAGE — HOLD ($134 TARGET): WIDE-MOAT LOGISTICS & 5.8 GW DATA CENTER FRANCHISE FAIRLY PRICED AT 4.94% 10Y UST")
br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.bold = True; br.font.color.rgb = RGB_NAVY

# 4 Quantified Page 1 Bullets
p1_bullets = [
    "**Wide-Moat Global Logistics Leader Inflecting Out of 2023–2025 Supply Digestion.** Prologis commands 1.23 billion sq ft of Owned & Managed (O&M) operating facilities across 20 countries (~$238B AUM) with 95.6% Q3 2026 occupancy, 75.9% retention, and 16% remaining lease mark-to-market (~$780M embedded NOI at spot rents). Following two consecutive 2026 guidance raises, FY2026E Core FFO is guided to $6.25–$6.29/sh (+7.9% YoY at our $6.27/sh estimate) with Cash Same-Store NOI accelerating to 7.00%–7.50% as industry construction starts sit >60% below peak.",
    "**5.8 GW Data Center Power Bank, Essentials Energy & Pending £14B SEGRO Expansion Unlock Multi-Year Optionality.** Leveraging infill substation access, Prologis scaled its data center power pipeline to 5.8 GW (1.7 GW secured, 4.1 GW advanced; $2.59B active development, 100% pre-leased) alongside >1.0–1.4 GW of installed solar/storage under Prologis Essentials. Separately, SEGRO plc shareholders approved (98.1% vote, Sep 28, 2026) Prologis's recommended £14.0B (~$18.8B) acquisition—creating a ~$269B AUM European logistics and London/Slough data-center leader upon expected H1 2027 close (modeled standalone ex-SEGRO pending closing).",
    "**Fortress A2/A Balance Sheet & Strategic Capital Fee Flywheel Buffer Refinancing Headwinds.** With Debt-to-Adjusted EBITDA at 4.5x, $8.8B liquidity, 3.2%–3.3% weighted average debt rate (7.9-year term), and $650M–$660M of sticky FY2026E Strategic Capital fee revenue (ex-promotes), Prologis enjoys a 100–250 bps funding moat vs. peers. However, refinancing $1.9B–$3.4B/yr of maturing low-coupon debt in a 4.94% 10Y Treasury environment tempers standalone Core FFO/sh growth to a 6.3% FY25A–FY30E CAGR ($5.81 to $7.89/sh [ASSUMPTION]).",
    "**Initiate at HOLD ($134.00 Target Price, +8.9% Total Return); Wait for ~$115.00 Entry Zone.** Blending DCF ($118.82 Perpetuity / $124.96 Exit Multiple at 8.27% WACC, 25% weight), P/FY27E Core FFO ($132.87 at 20.0x, 30%), EV/FY27E Adj. EBITDA ($143.88 at 19.0x, 25%), and Private-Market NAV ($140.09 at 5.25% cap rate, 20%) yields $134.00 (+5.6% price upside + 3.4% dividend). While PLD is a premier core compounder (4.9/5 moat), current multiples (20.2x FY26E / 19.1x FY27E Core FFO) reflect fair value at ~5% rates; a pullback toward ~$115.00 (~17.3x FY27E FFO) or rate relief below 4.25% would create an asymmetric Buy.",
]
for b in p1_bullets:
    bp_i = add_bullet(doc, b, symbol="■", size=7.6)
    bp_i.paragraph_format.space_after = Pt(1.5)
    bp_i.paragraph_format.line_spacing = 1.03

# Page 1 Financial & Valuation Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
p1_cols = [4, 5, 7, 8, 9]
p1_hdrs = ["Key Metric ($M, except per share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
p1_rows = [
    ["Total Consolidated Revenue ($M)"] + [fmt_num(ws_is.cell(9, c).value, "curr") for c in p1_cols],
    ["Prologis-Share Adjusted EBITDA ($M)*"] + [fmt_num(ws_is.cell(45, c).value, "curr") for c in p1_cols],
    ["GAAP Diluted EPS ($/sh)"] + [fmt_num(ws_is.cell(34, c).value, "ps") for c in p1_cols],
    ["Core FFO / Diluted Share ($/sh)*"] + [fmt_num(ws_is.cell(53, c).value, "ps") for c in p1_cols],
    ["AFFO / Diluted Share ($/sh)*"] + [fmt_num(ws_is.cell(57, c).value, "ps") for c in p1_cols],
    ["Dividends / Common Share ($/sh)"] + [fmt_num(ws_is.cell(58, c).value, "ps") for c in p1_cols],
    ["P / Core FFO (x) | EV / Adj. EBITDA (x)"] + [f"{CUR_PX/ws_is.cell(53,c).value:.1f}x | {(EV_CONS*1000.0)/ws_is.cell(45,c).value:.1f}x" for c in p1_cols],
]
add_data_table(
    doc, "Prologis, Inc. — Headline Financial & Valuation Summary (Standalone Basis)",
    p1_hdrs, p1_rows,
    "Prologis FY2025 Form 10-K, Q3 2026 Form 10-Q/Release, internal draft model [ASSUMPTION]. *Non-GAAP REIT metrics explicitly reconciled in Section 5.",
    highlight_rows={3, 6}, col_widths=[2.4, 0.92, 0.92, 0.92, 0.92, 0.92], font_size=7.2, cell_pad=20
)

# ==============================================================================
# PAGE 2: TABLE OF CONTENTS
# ==============================================================================
h_toc = add_h1(doc, "Table of Contents")
h_toc.paragraph_format.page_break_before = True
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"
r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
toc_items = [
    ("Page 1",  "Initiating Coverage Tearsheet — Rating, Price Target ($134.00) & Headline Financials"),
    ("Page 2",  "Table of Contents"),
    ("Sec. 1",  "Investment Thesis & Balanced Risk Matrix (5 Pillars + Disconfirming Evidence)"),
    ("Sec. 2",  "Company Overview & Industry Analysis (Company 101 — 9 Subsections + 4 Inline Charts)"),
    ("Sec. 2.1–2.3", "Company Overview, 43-Year History (incl. SEGRO £14B Deal), Management Team & Governance"),
    ("Sec. 2.4–2.5", "Products & Services (Logistics, 5.8 GW Data Centers, Strategic Capital, Essentials) & Customers"),
    ("Sec. 2.6–2.9", "Industry Overview, Competitive Landscape (8 Peers), TAM Sizing & 11 Categorized Risks"),
    ("Sec. 3",  "Financial Analysis, 5-Year Projections (FY26E–FY30E) & Bear/Base/Bull Scenarios (7 Charts)"),
    ("Sec. 4",  "Valuation Analysis — WACC (8.27%), DCF & 5×5 Sensitivity, 8-Peer Comps, NAV & Football Field"),
    ("App. A",  "Extended Financial Model Tables (Consolidated Cash Flow Statement & Balance Sheet)"),
    ("App. B",  "Data Sources & References (Primary SEC EDGAR Filings, Releases & Peer Disclosures)"),
    ("App. C",  "Disclosures & Important Disclaimers (Draft Status, Rating Scale & Analyst Review Sign-Off)"),
]
add_data_table(doc, "Report Navigation & Section Overview", ["Section", "Contents"], [[a, b] for a, b in toc_items],
               "Prologis, Inc. (NYSE: PLD) Initiating Coverage Draft (November 28, 2026). Press F9 in Word to refresh dynamic page field.",
               highlight_rows={0, 2, 3, 7, 8}, col_widths=[1.1, 5.9], font_size=8.5)

# ==============================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# ==============================================================================
doc.add_page_break()
add_h1(doc, "1. Investment Thesis & Key Risks")

add_h2(doc, "1.1 Core Investment Thesis — Category-of-One Franchise, Rate-Constrained Entry")
add_body(doc, "We initiate standalone coverage of Prologis, Inc. (NYSE: PLD) with a **HOLD** rating and a **12-month Price Target of $134.00**, representing **+5.6% price appreciation** and **+8.9% expected total return** including the **$4.28/share (3.37%)** forward dividend yield from the November 27, 2026 closing price of **$126.95**. Our rating reflects a sharp distinction between **business quality** (exceptionally wide 4.9/5.0 moat, durable operating momentum, and transformational digital-infrastructure optionality) and **entry valuation** in a **4.94% 10-year U.S. Treasury** interest-rate regime.")

thesis_pillars = [
    "**Pillar 1 — Infill Supply-Barrier Moat & Embedded Lease Mark-to-Market ($780M NOI Runway):** Prologis's 1.23 billion sq ft O&M operating portfolio is deliberately concentrated in land-constrained Tier-1 consumption hubs (Southern California, Northern New Jersey, San Francisco Bay Area, London, Paris, Tokyo, Mexico City). Despite localized 2023–2025 bulk-warehouse supply digestion, PLD achieved **95.6% period-end occupancy** in Q3 2026 (including ~97% in Southern California vs. 93.5% market occupancy), signed 60 MSF in Q3 2026 (after a record 228 MSF in FY2025), and rolled leases at **+38.0% net effective / +23.4% cash rent spreads**. With **16% remaining lease mark-to-market** (~$780 million of embedded annual NOI at spot rents) and 2026–2027 expiring rents averaging just $7.70–$8.21/sq ft vs. >$10–$12 spot rents, Prologis has high visibility into **7.00%–7.50% FY2026E** and **5.0%–6.0% FY2027E–FY2028E** Cash Same-Store NOI growth `[ASSUMPTION]`.",
    "**Pillar 2 — 5.8 GW Data Center Power Bank & Prologis Essentials Energy Ecosystem:** Utility interconnection scarcity—not capital—is the binding constraint on global AI and cloud expansion. Prologis has leveraged its infill industrial land bank and substation adjacency to assemble a **5.8 GW data center power pipeline** (1.7 GW secured, 4.1 GW advanced stages; ~1.0 GW under letters of intent; **$2,588 million TEI** actively under construction, **100% pre-leased**). Developing powered shells at 7.5%–10%+ yields (`[ASSUMPTION]`) vs. ~6.0%–6.5% exit cap rates creates **$5.5B–$9.5B+ ($5.50–$9.75/share)** of multi-year NAV upside, complemented by **>1.0–1.4 GW** of installed rooftop solar and storage under Prologis Essentials.",
    "**Pillar 3 — Fortress A2/A Balance Sheet & Asset-Light Strategic Capital Flywheel:** Rated **A2 (Moody's) / A (S&P)** with **4.5x Debt/Adjusted EBITDA**, **$8.8 billion** of available liquidity, a **3.2%–3.3% weighted average debt rate** (7.9-year maturity), and **98%–99% USD earnings hedging** through 2027, Prologis enjoys a decisive 100–250 bps borrowing-cost advantage over BBB and private-equity competitors. Its **10 unconsolidated co-investment ventures** ($62.7B GBV across 564 MSF) generate **$650M–$660M** of sticky FY2026E asset-management fees (ex-promotes) while serving as perpetual equity partners to absorb stabilized developments.",
    "**Pillar 4 — Transformative £14.0B SEGRO plc Consolidation (Pending H1 2027 Close):** Announced August 4, 2026 and approved by **98.1%** of SEGRO shareholders on September 28, 2026 (0.0920 PLD shares per SEGRO share; partial cash alternative capped at £3.5B), the recommended combination lifts pro forma AUM to **~$269 billion**, doubles down on supply-constrained UK/European urban logistics, and adds SEGRO's crown-jewel Slough Trading Estate data-center cluster outside London. Because closing remains subject to UK court sanction and regulatory clearances (expected H1 2027), our base financial model remains **standalone ex-SEGRO**, with pro forma synergies and integration risks explicitly assessed as an asymmetric catalyst.",
    "**Pillar 5 — Valuation Discipline at 4.94% 10-Year Treasury Yields Favors Patience (~$115 Entry Zone):** With 10Y UST yields near 5% lifting our gross-cap WACC to **8.27%** and pushing PLD's marginal refinancing rate toward ~5.10%, standalone Core FFO/share compounds at a steady **6.3% FY25A–FY30E CAGR** ($5.81 to $7.89/sh `[ASSUMPTION]`). At $126.95 (20.2x FY26E / 19.1x FY27E Core FFO), risk/reward is balanced (+8.9% expected 12M total return vs. our +15% Buy hurdle). We highlight **~$115.00** (~17.3x FY27E Core FFO, ~+20% total return to our $134 target) as our disciplined Buy entry trigger.",
]
for tp in thesis_pillars:
    add_bullet(doc, tp, symbol="■", size=9.2)

add_chart(doc, "chart_13_operating_kpis_dashboard.png", "Prologis Core REIT Operating KPIs Dashboard (FY2022A–FY2030E)", "Prologis FY2022–FY2025 Earnings Releases, Q3 2026 10-Q/Release, internal draft model [ASSUMPTION].")

add_h2(doc, "1.2 Balanced Risk Matrix & Disconfirming Evidence")
add_body(doc, "In keeping with institutional research objectivity, we highlight four primary disconfirming risks that could drive shares toward our **$119.34 Bear Case**: (1) **Higher-for-Longer Interest Rates & Refinancing Wall** — sustained >5.25%–5.50% 10Y Treasury yields would lift industrial cap rates above 5.75%–6.00% and raise refinancing costs on $1.9B–$3.4B of annual debt maturities through 2030; (2) **Global Trade Tariffs & Southern California Exposure** — escalating tariff barriers could slow West Coast port container inflows (Southern California generates ~$348M/qtr Prologis-share NOI, ~20% of share NOI, and pure-play peer REXR posted -2.6% Q3 2026 SSNOI); (3) **SEGRO plc £14B Regulatory & Cross-Border Integration Risk** — UK/EU antitrust remedies, GBP/EUR macro weakness, or ~11%–12% equity issuance overhang; and (4) **Compressing Lease Mark-to-Market** — as MTM narrows from 16% toward ~10% by FY2029E–FY2030E, SSNOI growth becomes increasingly reliant on positive spot market rent growth (3%–5%). Detailed assessments of all 11 categorized risks appear in Section 2.9 below.")

# ==============================================================================
# SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE CONVERTED TO WORD STYLES + INLINE CHARTS)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "2. Company Overview & Industry Analysis (Company 101)")

# Parse Task 1 Markdown cleanly (skipping title/TOC/Data Sources which move to Appendix B)
t1_text = TASK1_MD.read_text(encoding="utf-8")
# Split by ## headings
sections_t1 = re.split(r"\n(?=## \d+\.)", t1_text)

# Map inline charts to specific Task 1 section numbers
inline_charts_t1 = {
    "1": [("chart_05_portfolio_footprint_by_region.png", "Unconsolidated Co-Investment Ventures Footprint & Gross Book Value ($62.7B, FY2025)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026), Item 2 & Note 4.")],
    "4": [("chart_08_data_center_pipeline.png", "Global Data Center Power Pipeline Trajectory & Q3 2026 Composition (5.8 GW)", "Prologis FY2025 Release, Q3 2026 Supplemental, internal draft projections [ASSUMPTION].")],
    "5": [
        ("chart_06_top_customers_diversification.png", "Top 10 Customers Share of Consolidated & O&M Net Effective Rent (FY2025)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026), Item 2."),
        ("chart_07_lease_expiration_ladder.png", "Consolidated Lease Expiration Schedule & Expiring In-Place Rent ($/sq ft)", "Prologis FY2025 Form 10-K (filed Feb 13, 2026); weighted avg NER $9.34/sq ft."),
    ],
}

def render_md_block(doc, md_block: str):
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("*End of Task") or ln.startswith("*Source:"):
            if ln.startswith("*Source:"):
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(5)
                r = p.add_run(ln.strip("*"))
                r.font.name = "Calibri"; r.font.size = Pt(8.0); r.italic = True; r.font.color.rgb = RGB_SLATE
            i += 1
            continue
        if ln.startswith("## "):
            # Renumber as 2.X
            m = re.match(r"## (\d+)\.\s+(.*)", ln)
            if m:
                add_h2(doc, f"2.{m.group(1)} {m.group(2)}")
            else:
                add_h2(doc, ln[3:])
            i += 1
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:])
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                hl_set = set()
                for r_idx, rl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in rl.strip("|").split("|")]
                    if any(c.startswith("**") for c in cells):
                        hl_set.add(r_idx)
                    body_rows.append([c.replace("**", "").replace("*", "") for c in cells])
                add_data_table(doc, "Top 10 Customers — Consolidated vs. Owned & Managed Portfolio (FY2025)", hdrs, body_rows,
                               "Prologis FY2025 Form 10-K (filed February 13, 2026), Item 2.", highlight_rows=hl_set, font_size=7.8)
            continue
        # Bullet / numbered list
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet(doc, ln[2:], symbol="•", size=9.2)
            else:
                m_num = re.match(r"^(\d+\.)\s+(.*)", ln)
                add_bullet(doc, m_num.group(2), symbol=m_num.group(1), size=9.2)
            i += 1
            continue
        # Normal paragraph
        add_body(doc, ln, space_after=4.5, size=9.3)
        i += 1

for sec in sections_t1[1:]:
    m = re.match(r"## (\d+)\.", sec.strip())
    sec_num = m.group(1) if m else ""
    if sec_num == "10":
        continue # Data Sources go cleanly into Appendix B with clickable hyperlinks!
    render_md_block(doc, sec)
    if sec_num in inline_charts_t1:
        for fn, tt, sr in inline_charts_t1[sec_num]:
            add_chart(doc, fn, tt, sr)

# ==============================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (EXTRACTED FROM EXCEL)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios")

add_h2(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 2026)")
add_body(doc, "Prologis delivered resilient top-line and cash-flow compounding across the 2022–2026 industrial cycle. Following the transformative $26.0 billion all-stock acquisition of Duke Realty in October 2022, consolidated revenue jumped **34.3% YoY** from **$5,973.7M** in FY2022A to **$8,023.4M** in FY2023A, then grew **+2.2%** in FY2024A (**$8,201.6M**, despite a -$528M decline in lumpy Strategic Capital promote revenues) and **+7.2%** in FY2025A (**$8,790.2M**). Momentum accelerated through the first nine months of 2026 (9M 2026 revenue **$7,110.7M**, +8.8% YoY), lifting **LTM Q3 2026 consolidated revenue to $9,363.4M**. Importantly, core **Rental Revenues** expanded uninterruptedly every single year—from **$4,913.2M** in FY2022A to **$8,158.9M** in FY2025A (+18.4% 3-year CAGR) and **$8,599.5M** in LTM Q3 2026—while triple-net lease structures preserved **75.4%–76.1%** Consolidated Real Estate Segment NOI margins throughout elevated inflation.")

add_body(doc, "On a non-GAAP REIT basis, **Core FFO per diluted share** rose from **$5.16** in FY2022A to **$5.61** in FY2023A (boosted by $0.51/sh net promotes), held steady at **$5.56** in FY2024A (+8.4% ex-promotes from $5.10 to $5.53), reached **$5.81** in FY2025A (+6.0% ex-promotes to $5.86), and climbed to **$6.16** on an LTM Q3 2026 basis ($4.73 in 9M 2026, +8.2% YoY). Management raised FY2026 Core FFO guidance twice during 2026 to **$6.25–$6.29/share** (midpoint **$6.27/sh**, matched exactly by our model). **Prologis-Share Adjusted EBITDA** rose from **$5,587.3M** in FY2022A to **$7,430.9M** in FY2025A and **$8,403.6M** in LTM Q3 2026, supporting a conservative **4.0x–4.5x** Net Debt / Adjusted EBITDA leverage profile and **+8.5% annual dividend growth** from $3.16/sh (FY22) to $4.28/sh (FY26E).")

add_chart(doc, "chart_02_revenue_and_growth.png", "Consolidated Total Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", "Prologis FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

# Revenue by Segment & Geography Table (from Excel Revenue Model)
rev_cols = [3, 4, 5, 6, 7, 8, 9, 11] # FY23A, FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E, FY30E
rev_hdrs = ["Revenue Line ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY30E"]
rev_rows = [
    ["Rental Revenues"] + [fmt_num(ws_rev.cell(7, c).value, "curr") for c in rev_cols],
    ["Dev Mgmt & Other (incl. Essentials)"] + [fmt_num(ws_rev.cell(8, c).value, "curr") for c in rev_cols],
    ["Total Real Estate Segment"] + [fmt_num(ws_rev.cell(9, c).value, "curr") for c in rev_cols],
    ["Strategic Capital Revenues"] + [fmt_num(ws_rev.cell(11, c).value, "curr") for c in rev_cols],
    ["Total Consolidated Revenue"] + [fmt_num(ws_rev.cell(12, c).value, "curr") for c in rev_cols],
    ["  United States (Consol.)"] + [fmt_num(ws_rev.cell(19, c).value, "curr") for c in rev_cols],
    ["  Other Americas (Consol.)"] + [fmt_num(ws_rev.cell(20, c).value, "curr") for c in rev_cols],
    ["  Europe (Consol., ex-SEGRO)"] + [fmt_num(ws_rev.cell(21, c).value, "curr") for c in rev_cols],
    ["  Asia (Consol.)"] + [fmt_num(ws_rev.cell(22, c).value, "curr") for c in rev_cols],
    ["  Reconciliation Check (Seg - Geo)"] + [fmt_num(ws_rev.cell(24, c).value, "curr") for c in rev_cols],
]
add_data_table(
    doc, "Consolidated Revenue Breakdown by Segment & Geography (FY2023A–FY2030E)",
    rev_hdrs, rev_rows,
    "Prologis FY2025 10-K Note 18, Q3 2026 10-Q Note 11, internal draft model (Revenue Model tab) [ASSUMPTION]. Note: International portfolios held predominantly in unconsolidated JVs.",
    highlight_rows={2, 4}, col_widths=[2.04, 0.62, 0.62, 0.62, 0.66, 0.61, 0.61, 0.61, 0.61], font_size=7.4
)

add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Consolidated Revenue Mix by Reportable Segment (FY2022A–FY2030E)", "Prologis FY2025 Form 10-K Note 18, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Consolidated Revenue by Geography (FY2023A–FY2030E, Excl. Unconsolidated JVs)", "Prologis FY2025 Form 10-K Note 18, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

add_h2(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E, Standalone Base Case)")
add_body(doc, "All forward financial forecasts (`[ASSUMPTION]`) model **Prologis on a standalone basis (excluding the unclosed SEGRO plc acquisition)** and are tightly anchored to Q3 2026 nine-month actuals and raised FY2026 guidance:")
proj_assump = [
    "**Rental Revenue Growth (FY26E +8.0%, FY27E +8.2%, tapering to +6.8% by FY30E):** Driven by (i) realization of the 16% remaining lease mark-to-market as 2026–2028 leases ($7.70–$9.17/sq ft) roll to market; (ii) ~3.5%–4.0% annual spot market rent growth as low industry starts lift O&M occupancy from 95.6% toward 96.8%; and (iii) ~$2.5B–$3.5B/yr net stabilized logistics and data-center deliveries. Consolidated revenue grows at a **7.8% FY25A–FY30E CAGR** from $8,790.2M to **$12,819.1M**.",
    "**Strategic Capital Revenue ($698M FY26E → $978M FY30E, +8.8% CAGR):** Anchored on FY2026 guidance ($650M–$660M fee revenue ex-promotes plus ~$43M gross 9M26 promotes), compounding via open-ended venture AUM growth, gradual performance-promote normalization, and potential launch of a dedicated Data Center co-investment fund.",
    "**Operating Margins & G&A Leverage:** Triple-net lease pass-throughs hold Rental Expenses at **23.8%–24.0%** of Rental Revenue (Consolidated Real Estate NOI margin **75.9%–76.1%**). Corporate G&A is anchored at **$520.0M** in FY2026E (midpoint of $515M–$525M guidance) and scales efficiently to **5.2% of revenue** (~22 bps of AUM) in FY27E–FY30E.",
    "**Realized Development Gains & Data Center Stabilization:** Anchored at **$650.0M** in FY2026E (exact midpoint of $600M–$700M guidance), scaling to **$750M–$919M/yr** through FY2030E as Prologis monetizes pre-leased hyperscale data centers from its 5.8 GW power pipeline alongside build-to-suit logistics starts.",
    "**Interest Expense & Refinancing Path (Zero Circularity):** Modeled on beginning-of-period gross debt at a gradually rising blended coupon (from **3.15%–3.25%** in FY2026E toward **4.1% by FY2030E**), reflecting ~10% of the debt stack refinancing annually at a **5.10% Base marginal multi-currency borrowing rate**. This transparent interest drag explains why Core FFO/share grows at a **6.3% FY25A–FY30E CAGR** ($5.81 → **$7.89/sh**) vs. 7.8% revenue growth.",
    "**Recurring CapEx, Development Deployment & Balance Sheet Integrity:** Recurring maintenance CapEx (**Property Improvements + Turnover Costs**) averages **9.8%–10.0%** of Rental Revenue (~$864M in FY26E rising to $1,153M in FY30E), while gross development CapEx ramps from **$3.4B** (FY26E) to **$4.5B** (FY30E), substantially recycled via **$3.0B–$4.1B/yr** of co-investment venture contributions and dispositions. Net Debt / Prologis-Share Adjusted EBITDA trends conservatively from **3.95x (FY26E)** to **3.48x (FY30E)**, with Balance Sheet Assets = Liabilities + Equity verified to **$0.00** in every historical and projected period.",
]
for pa in proj_assump:
    add_bullet(doc, pa, symbol="•", size=9.1)

# Full Income Statement & REIT FFO Table (from Excel Income Statement)
is_cols = [3, 4, 5, 7, 8, 9, 10, 11] # FY23A..FY25A, FY26E..FY30E
is_hdrs = ["Income Statement & REIT Metrics ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
is_rows = [
    ["Total Consolidated Revenues"] + [fmt_num(ws_is.cell(9, c).value, "curr") for c in is_cols],
    ["Rental & Other Operating Expenses"] + [fmt_num(ws_is.cell(11, c).value + ws_is.cell(15, c).value, "curr") for c in is_cols],
    ["Strategic Capital Expenses"] + [fmt_num(ws_is.cell(12, c).value, "curr") for c in is_cols],
    ["General & Administrative (G&A)"] + [fmt_num(ws_is.cell(13, c).value, "curr") for c in is_cols],
    ["Depreciation & Amortization (D&A)"] + [fmt_num(ws_is.cell(14, c).value, "curr") for c in is_cols],
    ["Net Operating Profit (Before Gains)"] + [fmt_num(ws_is.cell(17, c).value, "curr") for c in is_cols],
    ["Gains on RE Dispositions (Dev + Other)"] + [fmt_num(ws_is.cell(19, c).value + ws_is.cell(20, c).value, "curr") for c in is_cols],
    ["GAAP Operating Income"] + [fmt_num(ws_is.cell(21, c).value, "curr") for c in is_cols],
    ["Earnings from Unconsolidated Entities"] + [fmt_num(ws_is.cell(22, c).value, "curr") for c in is_cols],
    ["Interest Expense"] + [fmt_num(ws_is.cell(23, c).value, "curr") for c in is_cols],
    ["Net Earnings to Common (GAAP)"] + [fmt_num(ws_is.cell(32, c).value, "curr") for c in is_cols],
    ["GAAP Diluted EPS ($/sh)"] + [fmt_num(ws_is.cell(34, c).value, "ps") for c in is_cols],
    ["Consolidated Real Estate NOI ($M)"] + [fmt_num(ws_is.cell(37, c).value, "curr") for c in is_cols],
    ["Prologis-Share Adjusted EBITDA ($M)*"] + [fmt_num(ws_is.cell(45, c).value, "curr") for c in is_cols],
    ["Core FFO ($M)*"] + [fmt_num(ws_is.cell(52, c).value, "curr") for c in is_cols],
    ["Core FFO / Diluted Share ($/sh)*"] + [fmt_num(ws_is.cell(53, c).value, "ps") for c in is_cols],
    ["AFFO / Diluted Share ($/sh)*"] + [fmt_num(ws_is.cell(57, c).value, "ps") for c in is_cols],
    ["Common Dividends / Share ($/sh)"] + [fmt_num(ws_is.cell(58, c).value, "ps") for c in is_cols],
]
add_data_table(
    doc, "Consolidated Income Statement & Non-GAAP REIT Reconciliations (FY2023A–FY2030E)",
    is_hdrs, is_rows,
    "Prologis FY2025 Form 10-K, FY2023–FY2025 & Q3 2026 Releases, internal draft model (Income Statement tab) [ASSUMPTION]. *Non-GAAP REIT metrics.",
    highlight_rows={0, 10, 13, 15}, col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61], font_size=7.3
)

add_chart(doc, "chart_10_noi_and_margins.png", "Consolidated Segment NOI & Triple-Net Margin Stability (FY2022A–FY2030E)", "Prologis FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_11_ebitda_comparison.png", "Consolidated GAAP EBITDA (Ex-Gains) vs. Prologis-Share Adjusted EBITDA", "Prologis FY2023–FY2025 Releases, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_12_core_ffo_affo_dividends.png", "Per-Share Earnings Power: Core FFO, AFFO, GAAP EPS & Dividends (FY2022A–FY2030E)", "Prologis Earnings Releases, Q3 2026 Guidance ($6.25–$6.29 Core FFO), internal draft model [ASSUMPTION].")
add_chart(doc, "chart_14_fcf_and_capital_deployment.png", "Cash Flow Generation: CFO, Recurring CapEx & Levered Operating FCF (FY22A–FY30E)", "Prologis FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_15_balance_sheet_leverage.png", "Balance Sheet Net Debt, Leverage Ratio & Debt Maturity Schedule (A2/A Rated)", "Prologis FY2025 Form 10-K (XBRL maturities), Q3 2026 10-Q, internal draft model [ASSUMPTION].")

add_h2(doc, "3.3 Scenario Analysis — Bear, Base & Bull Cases (`Scenarios` Tab)")
add_body(doc, "Our workbook incorporates a single live `Case` selector (`Scenarios!B5`, 1=Bear, 2=Base, 3=Bull) driving all operating and valuation tabs simultaneously. Probability-weighting our three scenarios (**20% Bear / 60% Base / 20% Bull**) yields an expected value of **$134.50/share**, tightly corroborating our **$134.00** Base 12-month Price Target:")

sc_hdrs = ["Scenario", "Prob.", "U.S. Rent Gr.", "Marg. Kd", "FY30E Core FFO", "Target P/FFO", "Cap Rate", "Implied Target", "Weighted"]
sc_rows = [
    ["Bear Case (1)", "20%", "4.8%/yr", "5.60%", f"${ws_sc['D35'].value:.2f}", "17.0x", "5.75%", f"${ws_sc['F35'].value:.2f}", f"${ws_sc['G35'].value:.2f}"],
    ["Base Case (2)", "60%", "7.4%/yr", "5.10%", f"${ws_sc['D36'].value:.2f}", "20.0x", "5.25%", f"${ws_sc['F36'].value:.2f}", f"${ws_sc['G36'].value:.2f}"],
    ["Bull Case (3)", "20%", "9.5%/yr", "4.40%", f"${ws_sc['D37'].value:.2f}", "22.5x", "4.75%", f"${ws_sc['F37'].value:.2f}", f"${ws_sc['G37'].value:.2f}"],
    ["Prob-Weighted", "100%", "—", "—", "—", "—", "—", f"${ws_sc['F38'].value:.2f}", f"${ws_sc['G38'].value:.2f}"],
]
add_data_table(
    doc, "Bear / Base / Bull Scenario Drivers & Probability-Weighted Expected Value",
    sc_hdrs, sc_rows,
    "Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    highlight_rows={1, 3}, col_widths=[1.1, 0.55, 0.85, 0.7, 0.95, 0.8, 0.65, 0.75, 0.65], font_size=7.6
)
add_chart(doc, "chart_16_scenario_comparison.png", "Bear / Base / Bull Implied 12-Month Target Prices & FY2030E Core FFO/sh", "Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

# ==============================================================================
# SECTION 4: VALUATION ANALYSIS (WACC, DCF, COMPS, NAV, FOOTBALL FIELD)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "4. Valuation Analysis & 12-Month Price Target")

add_h2(doc, "4.1 Multi-Methodology Triangulation & Weighting")
add_body(doc, "For a global UPREIT holding **$11.51 billion** of GAAP carrying value in 10 unconsolidated co-investment ventures ($62.7B gross book value of real estate), no single valuation lens suffices. We triangulate across **four institutional methodologies**—weighting **P/FY27E Core FFO (30%)**, **EV/FY27E Prologis-Share Adjusted EBITDA (25%)**, **Consolidated DCF (25%: 15% Perpetuity + 10% Exit Multiple)**, and **Private-Market Implied Cap Rate NAV (20%)**—and cross-check against **P/FY27E AFFO (0% weight)**.")

val_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Upside vs. $126.95"]
val_rows = []
for r in range(18, 25):
    val_rows.append([
        str(ws_val.cell(r, 1).value),
        fmt_num(ws_val.cell(r, 2).value, "ps"),
        fmt_num(ws_val.cell(r, 3).value, "ps"),
        fmt_num(ws_val.cell(r, 4).value, "ps"),
        fmt_num(ws_val.cell(r, 5).value, "pct"),
        fmt_num(ws_val.cell(r, 6).value, "ps"),
        fmt_num(ws_val.cell(r, 7).value, "pct"),
    ])
add_data_table(
    doc, "Multi-Methodology Valuation Summary & Blended 12-Month Price Target ($134.00)",
    val_hdrs, val_rows,
    "Internal draft model (Valuation Summary tab, audited via recalc_xlsx.py & validate_dcf.py) [ASSUMPTION].",
    highlight_rows={6}, col_widths=[2.65, 0.72, 0.72, 0.72, 0.62, 0.78, 0.79], font_size=7.7
)
add_chart(doc, "chart_32_valuation_football_field.png", "Valuation Football Field — Implied Range vs. Current ($126.95) & Target ($134.00)", "Internal draft model (Valuation Summary tab), Yahoo Finance 52-week range ($122.15–$152.14) [ASSUMPTION].")

add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & WACC Build")
add_body(doc, f"Our DCF employs a **3-tranche gross-capitalization (`E + D + P`) WACC of {WACC_PCT:.2f}%** (`WACC` tab): Market Equity **$123,657.6M** (77.02% weight, CAPM `Ke = 9.31%` using live 4.94% 10Y UST `^TNX`, 4.75% ERP, and 0.92 blended beta), Gross Debt **$36,832.5M** (22.94% weight, after-tax `Kd = 4.79%` on 5.10% marginal multi-currency rate and 6.0% REIT tax rate), and Series Q Preferred **$63.9M** (0.04% weight, `Kp = 8.54%`). Explicit FY2026E–FY2030E Consolidated UFCF ($6,047M rising to $8,228M; SBC fully expensed, recurring property improvements and turnover costs deducted) is discounted mid-year (`0.5..4.5` yrs) for **$29,122.3M** of explicit PV.")

add_body(doc, f"Under the **Perpetuity Growth Method** (`g = 3.00%`, discounted mid-year at `4.5` yrs), PV of Terminal Value is **$112,048.0M** (**79.4% of EV**), producing an Implied EV of **$141,170.3M**. Applying our complete Q3 2026 equity bridge (`-$36,832.5M` Gross Debt, `-$63.9M` Preferred, `-$3,312.1M` Third-Party Consolidated Venture NCI [OP units included in 974.065M diluted shares], `+$3,273.5M` Cash & Short-Term Investments, and `+$11,505.5M` Unconsolidated Entities at conservative GAAP carrying value) yields **$118.82/share** (vs. **$124.96/share** under our **18.0x FY30E Consolidated EBITDA Exit Multiple** cross-check, strictly discounted end-of-year at `5.0` yrs). *Terminal Value Concentration Disclosure:* At 79.4% of EV, TV exceeds the 50%–70% mature-company diagnostic band—an expected structural feature of perpetual-life real estate assets that we disclose transparently without tuning WACC or `g` and mitigate via 75% weighting on near-term FFO/EBITDA/NAV benchmarks.")

# 5x5 Sensitivity Table + Heatmap
s_hdrs = ["WACC \\ Terminal g"] + [fmt_num(ws_dcf.cell(43, c).value, "pct2") for c in range(2, 7)]
s_rows = []
for r in range(44, 49):
    s_rows.append([fmt_num(ws_dcf.cell(r, 1).value, "pct2")] + [fmt_num(ws_dcf.cell(r, c).value, "ps") for c in range(2, 7)])
add_data_table(
    doc, "DCF Perpetuity 5×5 Sensitivity Matrix — Implied Share Price ($/sh)",
    s_hdrs, s_rows,
    "Internal draft model (DCF tab live SUMPRODUCT grid); Base Case = $118.82 at 8.27% WACC & 3.00% g [ASSUMPTION].",
    highlight_rows={2}, col_widths=[1.75, 1.05, 1.05, 1.05, 1.05, 1.05], font_size=8.0
)
add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "DCF Sensitivity 2-Way Heatmap (WACC vs. Terminal Growth Rate g)", "Internal draft model (DCF tab, float-formatted live SUMPRODUCT grid) [ASSUMPTION].", width_in=5.8)

add_h2(doc, "4.3 Comparable Public REITs & Private-Market NAV Cross-Check")
add_body(doc, "Benchmarking Prologis against **8 institutional REITs** (5 core U.S. industrial peers: `REXR`, `FR`, `EGP`, `STAG`, `TRNO`; cold-storage peer `COLD`; and digital infrastructure leaders `EQIX`, `DLR`) confirms PLD trades at **20.2x FY26E Core FFO**, **19.1x FY27E Core FFO**, **21.3x FY27E AFFO**, and **17.2x FY27E EV/Adjusted EBITDA** vs. 8-peer medians of **18.9x**, **17.7x**, **20.9x**, and **16.3x** (core 5 industrial medians: **17.7x / 16.6x / 19.9x / 15.0x**). Applying a justified ~10%–15% blue-chip scale/moat/data-center premium (**20.0x FY27E Core FFO → $132.87**; **19.0x FY27E Adj. EBITDA → $143.88**) alongside our **Private-Market NAV ($140.09 Base at 5.25% cap rate**, incorporating $6.38B for Strategic Capital fees and $13.5B for Land/CIP/5.8 GW Data Center Power Bank) corroborates our **$134.00** 12-month Price Target.")

# Full Comps Table (including mandatory Max / 75th / Median / 25th / Min)
c_hdrs = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "P/26E FFO", "P/NTM FFO", "P/NTM AFFO", "EV/EBITDA", "Imp. Cap"]
c_rows = []
for r in list(range(6, 15)) + [17, 18, 19, 20, 21, 22]:
    nm = str(ws_comp.cell(r, 1).value or "")
    tk = str(ws_comp.cell(r, 2).value or "—")
    px = fmt_num(ws_comp.cell(r, 4).value, "ps") if r <= 14 else "—"
    mc = fmt_num(ws_comp.cell(r, 5).value, "int")
    ev = fmt_num(ws_comp.cell(r, 7).value, "int")
    m1 = fmt_num(ws_comp.cell(r, 12).value, "mult")
    m2 = fmt_num(ws_comp.cell(r, 13).value, "mult")
    m3 = fmt_num(ws_comp.cell(r, 14).value, "mult")
    m4 = fmt_num(ws_comp.cell(r, 15).value, "mult")
    ic = fmt_num(ws_comp.cell(r, 16).value, "pct")
    c_rows.append([nm[:24], tk, px, mc, ev, m1, m2, m3, m4, ic])
add_data_table(
    doc, "Comparable Public REIT Valuation Multiples & Statistical Summary (Nov 27, 2026)",
    c_hdrs, c_rows,
    "Yahoo Finance close (Nov 27, 2026), Q3 2026 peer earnings releases, internal draft model (Comparable Companies tab) [ASSUMPTION].",
    highlight_rows={8, 11, 14}, col_widths=[1.42, 0.50, 0.62, 0.68, 0.70, 0.62, 0.62, 0.64, 0.62, 0.58], font_size=7.0
)
add_chart(doc, "chart_24_peer_comps_multiples.png", "Peer Benchmarking — P/NTM Core FFO & EV/NTM Adjusted EBITDA (Nov 27, 2026)", "Yahoo Finance (Nov 27, 2026), Q3 2026 peer releases, internal draft model [ASSUMPTION].")

# NAV Table
nav_hdrs = ["Private-Market NAV Component (FY2027E Run-Rate, $M)", "Bear (5.75% Cap)", "Base (5.25% Cap)", "Bull (4.75% Cap)"]
nav_rows = []
for r in [6, 7, 8, 9, 10, 11, 12, 13, 14]:
    mode = "pct2" if r == 7 else ("ps" if r == 14 else "curr")
    nav_rows.append([str(ws_val.cell(r, 1).value)] + [fmt_num(ws_val.cell(r, c).value, mode) for c in (2, 3, 4)])
add_data_table(
    doc, "Private-Market Net Asset Value (NAV) Cross-Check (Prologis Share)",
    nav_hdrs, nav_rows,
    "Internal draft model (Valuation Summary tab); 5.25% Base cap rate anchored on Q3 2026 dispositions (5.1%) [ASSUMPTION].",
    highlight_rows={5, 7, 8}, col_widths=[3.7, 1.1, 1.1, 1.1], font_size=7.8
)

add_h2(doc, "4.4 Upcoming Catalysts & SEGRO plc Pro Forma Cross-Check")
cats = [
    "**FY2026 Full-Year Earnings & FY2027 Guidance (January 2027):** Confirmation of $6.25–$6.29 Core FFO/sh and visibility into FY2027 Cash SSNOI (5.5%–6.5%), occupancy >96%, and Southern California recovery.",
    "**SEGRO plc Acquisition Closing & LSE Secondary Listing (H1 2027):** Following SEGRO shareholders' 98.1% approval (Sep 28, 2026), regulatory approvals and UK court sanction will close the £14.0B (~$18.8B) transaction, lifting pro forma AUM to ~$269B with modest ~1%–2% Year-1 Core FFO accretion `[ASSUMPTION]` and deep London/Slough data-center upside.",
    "**Hyperscale Data Center LOI Conversions & Potential Dedicated DC Fund (2027):** Converting ~1.0 GW of active data-center LOIs into pre-leased construction starts and potentially launching a third-party Strategic Capital Data Center vehicle.",
    "**Interest-Rate Inflection (2027):** Each -50 bps drop in 10Y Treasury yields lifts DCF fair value by +$15/share and would catalyze P/Core FFO multiple expansion back toward 21x–22x.",
]
for ct in cats:
    add_bullet(doc, ct, symbol="▸", size=9.1)

# ==============================================================================
# APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CASH FLOW & BALANCE SHEET)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "Appendix A: Extended Financial Model Tables (Cash Flow & Balance Sheet)")

cf_hdrs = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
cf_rows = [
    ["Consolidated Net Earnings"] + [fmt_num(ws_cf.cell(6, c).value, "curr") for c in is_cols],
    ["Depreciation & Amortization"] + [fmt_num(ws_cf.cell(7, c).value, "curr") for c in is_cols],
    ["Stock-Based Compensation"] + [fmt_num(ws_cf.cell(8, c).value, "curr") for c in is_cols],
    ["Less: Real Estate Disposition Gains"] + [fmt_num(ws_cf.cell(9, c).value, "curr") for c in is_cols],
    ["Other Non-Cash & Working Capital"] + [fmt_num(ws_cf.cell(10, c).value + ws_cf.cell(11, c).value, "curr") for c in is_cols],
    ["Cash Provided by Operating Act. (CFO)"] + [fmt_num(ws_cf.cell(12, c).value, "curr") for c in is_cols],
    ["Real Estate Development CapEx"] + [fmt_num(ws_cf.cell(15, c).value, "curr") for c in is_cols],
    ["Recurring CapEx (Prop Imp + Turnover)"] + [fmt_num(ws_cf.cell(16, c).value + ws_cf.cell(17, c).value, "curr") for c in is_cols],
    ["Real Estate Acquisitions"] + [fmt_num(ws_cf.cell(18, c).value, "curr") for c in is_cols],
    ["Proceeds from Dispositions & Contrib."] + [fmt_num(ws_cf.cell(19, c).value, "curr") for c in is_cols],
    ["Cash Used in Investing Act. (CFI)"] + [fmt_num(ws_cf.cell(21, c).value, "curr") for c in is_cols],
    ["Levered Operating FCF (CFO - Rec CapEx)"] + [fmt_num(ws_cf.cell(22, c).value, "curr") for c in is_cols],
    ["Net Debt Issuance / (Repayment)"] + [fmt_num(ws_cf.cell(25, c).value, "curr") for c in is_cols],
    ["Common & Preferred Dividends Paid"] + [fmt_num(ws_cf.cell(27, c).value, "curr") for c in is_cols],
    ["Cash Provided/(Used) Financing (CFF)"] + [fmt_num(ws_cf.cell(29, c).value, "curr") for c in is_cols],
    ["Ending Cash & Cash Equivalents"] + [fmt_num(ws_cf.cell(33, c).value, "curr") for c in is_cols],
]
add_data_table(
    doc, "Consolidated Cash Flow Statement Summary (FY2023A–FY2030E)",
    cf_hdrs, cf_rows,
    "Prologis FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Cash Flow Statement tab) [ASSUMPTION].",
    highlight_rows={5, 11, 15}, col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61], font_size=7.3
)

bs_cols = [3, 4, 5, 6, 7, 8, 9, 11] # FY23A, FY24A, FY25A, Q3 26A, FY26E, FY27E, FY28E, FY30E
bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 2026A", "FY26E", "FY27E", "FY28E", "FY30E"]
bs_rows = [
    ["Net Real Estate Properties"] + [fmt_num(ws_bs.cell(9, c).value, "curr") for c in bs_cols],
    ["Investments in Unconsolidated Entities"] + [fmt_num(ws_bs.cell(10, c).value, "curr") for c in bs_cols],
    ["Cash & Cash Equivalents"] + [fmt_num(ws_bs.cell(12, c).value, "curr") for c in bs_cols],
    ["Other Assets (incl. HFS & ST Inv.)"] + [fmt_num(ws_bs.cell(11, c).value + ws_bs.cell(13, c).value, "curr") for c in bs_cols],
    ["Total Assets"] + [fmt_num(ws_bs.cell(14, c).value, "curr") for c in bs_cols],
    ["Total Gross Debt"] + [fmt_num(ws_bs.cell(16, c).value, "curr") for c in bs_cols],
    ["AP, Accrued & Other Liabilities"] + [fmt_num(ws_bs.cell(17, c).value + ws_bs.cell(18, c).value, "curr") for c in bs_cols],
    ["Total Liabilities"] + [fmt_num(ws_bs.cell(19, c).value, "curr") for c in bs_cols],
    ["Prologis, Inc. Stockholders' Equity"] + [fmt_num(ws_bs.cell(25, c).value, "curr") for c in bs_cols],
    ["Noncontrolling Interests (3P + OP)"] + [fmt_num(ws_bs.cell(26, c).value, "curr") for c in bs_cols],
    ["Total Equity"] + [fmt_num(ws_bs.cell(27, c).value, "curr") for c in bs_cols],
    ["Balance Sheet Check (A - L - E)"] + [fmt_num(ws_bs.cell(29, c).value, "curr") for c in bs_cols],
    ["Net Debt / Adj. EBITDA (x)"] + [fmt_num(ws_bs.cell(36, c).value, "mult") for c in bs_cols],
]
add_data_table(
    doc, "Consolidated Balance Sheet Summary & Leverage Check (FY2023A–FY2030E)",
    bs_hdrs, bs_rows,
    "Prologis FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Balance Sheet tab) [ASSUMPTION].",
    highlight_rows={4, 7, 10, 11}, col_widths=[2.04, 0.62, 0.62, 0.62, 0.66, 0.61, 0.61, 0.61, 0.61], font_size=7.3
)

# ==============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# ==============================================================================
doc.add_page_break()
add_h1(doc, "Appendix B: Data Sources & References")
add_body(doc, "All historical financial statements, portfolio metrics, executive biographies, and peer comparables in this draft report were compiled from primary SEC EDGAR filings, official investor relations releases, and market data feeds as of November 28, 2026:")

source_groups = [
    ("Primary SEC Filings — Prologis, Inc. (CIK 0001045609)", [
        ("FY2025 Annual Report on Form 10-K (filed Feb 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1045609/000119312526051453/pld-20251231.htm"),
        ("Q3 2026 Quarterly Report on Form 10-Q (filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/1045609/000119312526436160/pld-20260930.htm"),
        ("2026 Definitive Proxy Statement on Form DEF 14A (filed Mar 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1045609/000119312526115132/d36709ddef14a.htm"),
        ("Form 8-K — Recommended Acquisition of SEGRO plc / Rule 2.7 (filed Aug 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1045609/000110465926089980/tm2621154d2_8k.htm"),
        ("Form 8-K — ATM Equity Program (filed Oct 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1045609/000110465926120653/tm2621013d3_8k.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001045609, accessed Nov 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001045609.json"),
    ]),
    ("Prologis Earnings Releases, Presentations & Transcripts", [
        ("Prologis Reports Third Quarter 2026 Results (Oct 15, 2026)", "https://ir.prologis.com/news-events/press-releases/detail/1055/prologis-reports-third-quarter-2026-results"),
        ("Prologis Reports Fourth Quarter & Full Year 2025 Results (Jan 21, 2026)", "https://ir.prologis.com/news-events/press-releases/detail/1029/prologis-reports-fourth-quarter-and-full-year-2025-results"),
        ("Prologis Reports Fourth Quarter & Full Year 2023 Results (Jan 17, 2024)", "https://ir.prologis.com/news-events/press-releases/detail/979/prologis-reports-fourth-quarter-and-full-year-2023-results"),
        ("Prologis Announces Recommended Acquisition of SEGRO plc (Aug 4, 2026)", "https://ir.prologis.com/news-events/press-releases/detail/1049/prologis-announces-recommended-acquisition-of-segro-plc"),
        ("Prologis Q3 2026 Earnings Call Transcript (Oct 15, 2026)", "https://www.fool.com/earnings/call-transcripts/2026/10/16/prologis-pld-q3-2026-earnings-call-transcript/"),
        ("Prologis Data Center Power & Energy Solutions Overview (Nov 2026)", "https://www.prologis.com/solutions/energy/data-center-power"),
    ]),
    ("Comparable Public REIT Earnings Releases & Market Data", [
        ("Rexford Industrial Realty (REXR) Q3 2026 Results (Oct 22, 2026)", "https://ir.rexfordindustrial.com/news-events/press-releases/detail/381/rexford-industrial-announces-third-quarter-2026-financial-results"),
        ("First Industrial Realty Trust (FR) Q3 2026 Results (Oct 21, 2026)", "https://investor.firstindustrial.com/news-releases/news-release-details/first-industrial-realty-trust-reports-third-quarter-2026-results"),
        ("EastGroup Properties (EGP) Q3 2026 Results (Oct 21, 2026)", "https://investor.eastgroup.net/2026-10-21-EastGroup-Properties-Announces-Third-Quarter-2026-Results"),
        ("STAG Industrial (STAG) Q3 2026 Results (Oct 27, 2026)", "https://www.stagindustrial.com/wp-content/uploads/2026/10/Q3-2026-Earnings-Release-10.27.26.pdf"),
        ("Terreno Realty (TRNO) Q3 2026 Financial Results (Nov 4, 2026)", "https://investors.terreno.com/news-presentations/press-releases/default.aspx"),
        ("Americold Realty Trust (COLD) Q3 2026 Results (Nov 5, 2026)", "https://ir.americold.com/press-releases/news-details/2026/Americold-Announces-Third-Quarter-2026-Results/default.aspx"),
        ("Equinix, Inc. (EQIX) Q3 2026 Results (Oct 28, 2026)", "https://newsroom.equinix.com/2026-10-28-Equinix-Reports-Third-Quarter-Results-and-Raises-2026-Guidance"),
        ("Digital Realty Trust (DLR) Q3 2026 Results (Oct 29, 2026)", "https://investor.digitalrealty.com/news-releases/news-release-details/digital-realty-reports-third-quarter-2026-results"),
    ]),
]
for grp, items in source_groups:
    add_h2(doc, grp)
    for title, url in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, title, url)
add_body(doc, "• Market Data: NYSE / NASDAQ closing prices, S&P 500 index history, and 10-Year U.S. Treasury yield (^TNX = 4.94%) retrieved via Yahoo Finance as of market close November 27, 2026.", size=8.8)

# ==============================================================================
# APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
# ==============================================================================
add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
disclosures = [
    "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. Do not distribute externally or rely upon for trading decisions prior to independent human review.",
    "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security. Any investment decision should be made in consultation with qualified financial and tax advisors taking into account individual objectives and risk tolerance.",
    "**Data Integrity, Non-GAAP & Assumption Notice:** Historical financial figures are sourced from primary SEC EDGAR filings and official company earnings releases cited herein. GAAP and Non-GAAP REIT metrics (Core FFO, AFFO, Adjusted EBITDA, Property NOI) are explicitly separated and reconciled. All forward projections, scenario parameters, WACC inputs, and valuation multiples represent illustrative analyst assumptions ([ASSUMPTION]) subject to review and revision. Any unverified or undisclosed figures are explicitly noted ([UNSOURCED] / N/D).",
    "**Standardized Rating Definitions:** Buy = Expected 12-month total return >= +15.0%; Hold = Expected 12-month total return between -10.0% and +15.0%; Sell = Expected 12-month total return <= -10.0%. Ratings reflect standalone fundamental valuation as of November 28, 2026 and do not incorporate unclosed M&A (SEGRO plc) into base consolidated projections.",
]
for d in disclosures:
    add_body(doc, d, space_after=5.0, size=8.8)

# Sign-Off Table
sign_tbl = doc.add_table(rows=2, cols=3)
sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(sign_tbl)
for j, h in enumerate(["Prepared for Review By", "Supervisory Review", "Draft Date"]):
    c = sign_tbl.rows[0].cells[j]
    set_cell_bg(c, HEX_LTBLUE)
    set_cell_margins(c, top=40, bottom=40, left=60, right=60)
    p = c.paragraphs[0]
    r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY
for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 28, 2026"]):
    c = sign_tbl.rows[1].cells[j]
    set_cell_margins(c, top=45, bottom=45, left=60, right=60)
    p = c.paragraphs[0]
    r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RGB_DARK

doc.save(OUT_DOCX)
print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) | Figures embedded: {fig_counter} | Tables: {table_counter}")
