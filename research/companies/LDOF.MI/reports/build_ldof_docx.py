#!/usr/bin/env python3
"""
Build institutional-grade Initiating Coverage DOCX report for Leonardo S.p.A.
(Borsa Italiana: LDO.MI | Watchlist: LDOF.MI).

Reads 100% deterministic recalculated financial & valuation outputs from
`research/companies/LDOF.MI/data/model_outputs_recalc.json` and embeds all 24
300-DPI institutional PNG charts from `research/companies/LDOF.MI/reports/charts/`.
Zero raw markdown tokens anywhere in output DOCX.
"""

from __future__ import annotations
import json
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE = Path("/home/antigravity/edipal/equity-research/research/companies/LDOF.MI")
DATA_JSON = BASE / "data" / "model_outputs_recalc.json"
CHART_DIR = BASE / "reports" / "charts"
OUT_DOCX = BASE / "reports" / "LDOF.MI_Initiation_Report_2026-11-30.docx"

M = json.loads(DATA_JSON.read_text(encoding="utf-8"))
H = M["headline"]
IS = M["is"]
CF = M["cf"]
BS = M["bs"]
SEG = M["segments"]
DCF = M["dcf"]

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
ALERT_BG = "FFF3CD"
ALERT_BORDER = "D97706"
GREEN_HEX = "1B7A43"
RED_HEX = "B91C1C"
BORDER_HEX = "BFBFBF"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1F, 0x29, 0x37)
GRAY_RGB = RGBColor(0x4B, 0x55, 0x63)
GREEN_RGB = RGBColor(0x1B, 0x7A, 0x43)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

doc = Document()

# Page margins: dense institutional layout (0.6" top/bottom, 0.65" left/right)
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.58)
    sec.bottom_margin = Inches(0.58)
    sec.left_margin = Inches(0.62)
    sec.right_margin = Inches(0.62)
    sec.different_first_page_header_footer = True

# Base Normal style
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(9.5)
normal.font.color.rgb = DARK_RGB
normal.paragraph_format.space_before = Pt(0)
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.13


# ---------------------------------------------------------------------------
# XML Helpers
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m_name, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m_name}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, color=NAVY_HEX, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


# Setup running header & footer (Pages 2+)
sec = doc.sections[0]
hdr = sec.header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hrun = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Leonardo S.p.A. (BIT: LDO.MI / Watchlist: LDOF.MI)  |  BUY  |  Target: €64.00")
hrun.font.name = "Calibri"
hrun.font.size = Pt(7.5)
hrun.font.color.rgb = GRAY_RGB
pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
hp._p.get_or_add_pPr().append(pBdr)

ftr = sec.footer
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr1 = fp.add_run("Initiating Coverage Draft — November 30, 2026  |  Prepared for [ANALYST NAME — REVIEW REQUIRED]  |  Page ")
fr1.font.name = "Calibri"
fr1.font.size = Pt(7.5)
fr1.font.color.rgb = GRAY_RGB
fr_pg = fp.add_run()
fr_pg.font.name = "Calibri"
fr_pg.font.size = Pt(7.5)
fr_pg.font.color.rgb = GRAY_RGB
add_page_number(fr_pg)


# ---------------------------------------------------------------------------
# Typography & Component Helpers
# ---------------------------------------------------------------------------
def add_h1(title: str, page_break: bool = False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    bdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(bdr)
    return p


def add_h2(title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_para(text: str, bold_prefix: str | None = None, italic: bool = False, size: float = 9.5, space_after: float = 4.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Calibri"
        rb.font.size = Pt(size)
        rb.font.bold = True
        rb.font.color.rgb = DARK_RGB
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.italic = italic
    r.font.color.rgb = DARK_RGB if not italic else GRAY_RGB
    return p


def add_bullet(bold_lead: str, text: str, symbol: str = "■ ", size: float = 9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    rb = p.add_run(bold_lead)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = DARK_RGB
    rt = p.add_run(text)
    rt.font.name = "Calibri"
    rt.font.size = Pt(size)
    rt.font.color.rgb = DARK_RGB
    return p


FIG_COUNTER = 0


def add_chart(filename: str, caption: str, source: str, width_in: float = 5.85):
    global FIG_COUNTER
    FIG_COUNTER += 1
    path = CHART_DIR / filename
    assert path.exists(), f"Missing chart file: {path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {FIG_COUNTER}: ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.8)
    r1.font.bold = True
    r1.font.color.rgb = NAVY_RGB
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.8)
    r2.font.bold = True
    r2.font.color.rgb = DARK_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(path), width=Inches(width_in))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.5)
    rs.font.italic = True
    rs.font.color.rgb = GRAY_RGB


def add_styled_table(
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    sub_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(8.8)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    bold_rows = bold_rows or set()
    sub_rows = sub_rows or set()

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_bold = i in bold_rows
        is_sub = i in sub_rows
        bg = SUB_HEX if is_sub else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or is_sub
            r.font.color.rgb = NAVY_RGB if is_sub else DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.italic = True
        rs.font.color.rgb = GRAY_RGB
    return tbl


def fmt_eur(v: float, dec: int = 0) -> str:
    if v < 0:
        return f"(€{abs(v):,.{dec}f})"
    return f"€{v:,.{dec}f}"


def fmt_pct(v: float, dec: int = 1, signed: bool = False) -> str:
    if signed:
        return f"{v*100:+.{dec}f}%"
    return f"{v*100:.{dec}f}%"


# ===========================================================================
# PAGE 1 — INSTITUTIONAL COVER SHEET & EXECUTIVE TEARSHEET
# ===========================================================================
# Draft banner
b_tbl = doc.add_table(rows=1, cols=1)
b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
bc = b_tbl.rows[0].cells[0]
bc.width = Inches(7.26)
set_cell_bg(bc, ALERT_BG)
set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
set_box_borders(b_tbl, color=ALERT_BORDER, sz="6")
bp = bc.paragraphs[0]
bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
br.font.name = "Calibri"
br.font.size = Pt(8.0)
br.font.bold = True
br.font.color.rgb = RGBColor(0x92, 0x40, 0x0E)

# Navy Institutional Header Banner
hdr_tbl = doc.add_table(rows=1, cols=2)
hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
c_l, c_r = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
c_l.width = Inches(5.36)
c_r.width = Inches(1.90)
set_cell_bg(c_l, NAVY_HEX)
set_cell_bg(c_r, NAVY_HEX)
set_cell_margins(c_l, top=55, bottom=55, left=100, right=50)
set_cell_margins(c_r, top=55, bottom=55, left=50, right=100)

pl = c_l.paragraphs[0]
pl.paragraph_format.space_after = Pt(1)
r_k = pl.add_run("INITIATING COVERAGE  |  EUROPEAN AEROSPACE, DEFENCE & SECURITY\n")
r_k.font.name = "Calibri"
r_k.font.size = Pt(7.8)
r_k.font.bold = True
r_k.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)

r_co = pl.add_run("LEONARDO S.p.A. (BIT: LDO.MI | Watchlist: LDOF.MI)\n")
r_co.font.name = "Calibri"
r_co.font.size = Pt(13.5)
r_co.font.bold = True
r_co.font.color.rgb = WHITE_RGB

r_sub = pl.add_run("Europe's Most Undervalued Multi-Domain Prime: €60.4B Backlog, €5.38B Strategic JV SOTP & Double-Digit ROS Inflection")
r_sub.font.name = "Calibri"
r_sub.font.size = Pt(8.5)
r_sub.font.italic = True
r_sub.font.color.rgb = RGBColor(0xE5, 0xE7, 0xEB)

pr = c_r.paragraphs[0]
pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
pr.paragraph_format.space_after = Pt(0)
r_dt = pr.add_run("November 30, 2026\n")
r_dt.font.name = "Calibri"
r_dt.font.size = Pt(8.2)
r_dt.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)
r_rat = pr.add_run("RATING: BUY\n")
r_rat.font.name = "Calibri"
r_rat.font.size = Pt(13.0)
r_rat.font.bold = True
r_rat.font.color.rgb = RGBColor(0x86, 0xEF, 0xAC)
r_tp = pr.add_run("12M Target: €64.00\n")
r_tp.font.name = "Calibri"
r_tp.font.size = Pt(10.5)
r_tp.font.bold = True
r_tp.font.color.rgb = WHITE_RGB
r_up = pr.add_run("Spot: €52.18 (+22.7% Upside)")
r_up.font.name = "Calibri"
r_up.font.size = Pt(8.2)
r_up.font.color.rgb = RGBColor(0xE5, 0xE7, 0xEB)

# Snapshot KPI Grid (4 columns x 4 rows)
sp = doc.add_paragraph()
sp.paragraph_format.space_before = Pt(2)
sp.paragraph_format.space_after = Pt(1)

kpi_tbl = doc.add_table(rows=4, cols=4)
kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_box_borders(kpi_tbl, color=NAVY_HEX, sz="6")
kpi_data = [
    [("Spot Price (2026-11-27)", "€52.18"), ("12M Target (Unrounded)", "€64.00 (€64.47)"), ("Market Cap (€M)", "€30,097.4M"), ("Core EV / Headline EV", "€30.8B / €34.7B")],
    [("52-Week Range (LDO.MI)", "€44.25 – €65.47"), ("Implied Price / Total Ret.", "+22.7% / +23.9%"), ("Diluted Shares (Net)", "576.80M"), ("9M26 Group Net Debt", "€3,325.0M")],
    [("Bear / Base / Bull Target", "€47 / €64 / €81"), ("FY26E Div. Yield", "1.3% (€0.66/sh)"), ("Strategic JVs Fair Value", "€5,376.6M (€9.32/sh)"), ("Market-Value NCI", "€2,705.0M (DRS+Telesp.)")],
    [("WACC / Terminal g", "7.55% / 2.50%"), ("DCF / EV-EBITDA / P/E", "€65.53 / €68.24 / €56.16"), ("9M26 Order Backlog", "€60,372M (2.8x LTM)"), ("MEF Sovereign Stake", "30.204% (Golden Power)")],
]
kw = [1.815, 1.815, 1.815, 1.815]
for r_idx, r_items in enumerate(kpi_data):
    row = kpi_tbl.rows[r_idx]
    prevent_row_split(row)
    bg = ZEBRA_HEX if r_idx % 2 == 1 else "FFFFFF"
    for c_idx, (k_lbl, k_val) in enumerate(r_items):
        cell = row.cells[c_idx]
        cell.width = Inches(kw[c_idx])
        set_cell_bg(cell, bg)
        set_cell_margins(cell, top=22, bottom=22, left=50, right=50)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        rk = p.add_run(k_lbl + "\n")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.0)
        rk.font.color.rgb = GRAY_RGB
        rv = p.add_run(k_val)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.3)
        rv.font.bold = True
        rv.font.color.rgb = GREEN_RGB if "22.7%" in k_val else NAVY_RGB

# 4 Quantified Investment Highlights on Page 1
add_h2("Investment Thesis Highlights")
add_bullet(
    "Deepest Core Valuation Discount in European Defense (9.6x FY27E Core EV/EBITDA vs. 17.0x EU Peers): ",
    "Marking Leonardo's disclosed equity-accounted stakes in listed Hensoldt (22.8%, €2.19B), Avio (19.3%, €0.35B), and 25%-owned missile champion MBDA (€2.30B at 16.0x FY25A earnings) plus TAS/ATR (€0.53B) yields €5,376.6M (€9.32/sh; +€3.54B above IFRS book). Even after deducting Leonardo DRS's 28.6% public minority at full Nasdaq market value (€2.39B) and Telespazio NCI (€0.31B), Core Consolidated Operations trade at €30.75B Core EV (9.6x FY27E Core EBITDA) — a ~40% discount to European primes.",
    size=8.4,
)
add_bullet(
    "All-Time Record €60.4B Backlog (+27.7% YoY) Locked In by NATO 5% & EU €800B ReArm Supercycle: ",
    "9M 2026A order intake surged +27.8% YoY to €23.27B (1.52x book-to-bill), prompting two upward revisions to FY2026 guidance (€29.5B orders). With €60.4B of backlog (2.82x LTM revenue), full-year consolidation of Iveco Defence Vehicles (€1.6B cash, March 2026, 11.2% ROS) and Raft LLC ($450M via DRS, November 30, 2026), we project a +10.3% FY25–30E revenue CAGR to €31.81B [ASSUMPTION].",
    size=8.4,
)
add_bullet(
    "Double-Digit EBITA Margin (ROS) Inflection & Aerostructures Turnaround: ",
    "Consolidated EBITA ROS reached 9.7% in Q3 2026 and is on track for 10.0% in FY2026E (€2,241M), expanding toward 12.2% (€3,881M) by FY2030E [ASSUMPTION] via €1.8B+ procurement efficiencies, higher-margin IDV/Raft/Cyber mix, and Aerostructures narrowing losses by 35% YoY in 9M 2026A (€(88)M on +44.1% revenue growth and 63 B787 deliveries) toward FY2028E breakeven.",
    size=8.4,
)
add_bullet(
    "Rapid Post-M&A Deleveraging to €2.78B Net Cash by FY2030E & Transformational Alliances: ",
    "First-ever positive LFL 9M FOCF (+€22M ex-IDV) underscores structural working-capital progress. Management FOCF expands from €1,011M (FY25A) to €1,439M (FY27E) and €2,424M (FY30E) [ASSUMPTION], reducing Net Debt from €3.33B (9M26A) to €2.41B (FY26E) and €2.78B Net Cash by FY30E — while LRMV (Rheinmetall), LBA Systems (Baykar), GCAP Edgewing, and Project Bromo Space (2027) unlock multi-decade European scale.",
    size=8.4,
)

# Page 1 Figure 1 (sized cleanly to sit right on Page 1!)
add_chart(
    "chart_01_stock_price_performance.png",
    "Leonardo S.p.A. (LDO.MI) — 3-Year Share Price Performance, Moving Averages & 12-Month Target (€64.00)",
    "yfinance daily OHLCV through 2026-11-27; Equity Research Valuation Model.",
    width_in=5.05,
)

# Page 1 Compact Financial Summary Table (FY2023A-FY2030E)
yrs_p1 = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
p1_rows = [
    ["Consolidated Revenues (€M)"] + [fmt_eur(IS["rev"][y]) for y in yrs_p1],
    ["  YoY Revenue Growth (%)"] + [fmt_pct(IS["rev_gr"][y], 1, True) for y in yrs_p1],
    ["Consolidated EBITA (€M)"] + [fmt_eur(IS["ebita"][y]) for y in yrs_p1],
    ["  EBITA Margin / ROS (%)"] + [fmt_pct(IS["ros"][y], 1) for y in yrs_p1],
    ["Adjusted Diluted EPS (€/sh)"] + [f"€{IS['eps_adj'][y]:.2f}" for y in yrs_p1],
    ["Management FOCF (€M)"] + [fmt_eur(CF["focf"][y]) for y in yrs_p1],
    ["Group Net Debt / (Cash) (€M)"] + [fmt_eur(BS["net_debt"][y]) for y in yrs_p1],
    ["Order Backlog (€M)"] + [fmt_eur(SEG["backlog"][y]) for y in yrs_p1],
]
add_styled_table(
    ["Financial Summary (€M / €)"] + yrs_p1,
    p1_rows,
    col_widths=[1.82] + [0.68] * 8,
    right_align_from=1,
    bold_rows={0, 2, 4, 5},
    font_size=7.4,
    caption="Table 1: Consolidated Financial Summary & Key Operating Projections (FY2023A–FY2030E, EU-IFRS) [FY26E–FY30E: ASSUMPTION]",
    source="Leonardo Audited Annual Reports (FY2023–FY2025); Equity Research Financial Model (LDOF.MI_Financial_Model_2026-11-30.xlsx).",
)


# ===========================================================================
# SECTION 1: EXECUTIVE INVESTMENT THESIS & KEY DEBATE POINTS
# ===========================================================================
add_h1("1. Executive Investment Thesis & Key Investor Debates", page_break=True)

add_para(
    "We initiate coverage of Leonardo S.p.A. (Borsa Italiana: LDO.MI; Watchlist: LDOF.MI) with a BUY rating and a 12-month target price of €64.00 (unrounded blended valuation of €64.47), implying +22.7% price upside and a +23.9% total return including our projected €0.66/share FY2026E dividend from the November 27, 2026 close of €52.18. Over the past three years, Leonardo has executed one of the sharpest fundamental turnarounds in European industrials — growing consolidated revenue from €14.1B (FY2021A) to €19.5B (FY2025A), restoring full investment-grade credit ratings (Moody's Baa2 Positive, S&P BBB Positive, Fitch BBB Stable as of April 2026), and lifting its order backlog to an all-time record €60.4B as of September 30, 2026."
)
add_para(
    "Yet following a 20% pullback from its €65.47 52-week peak — driven by temporary uncertainty surrounding Italy's May 2026 CEO transition, post-IDV working-capital seasonality, and periodic Ukraine ceasefire headlines — Leonardo now trades at a striking valuation disconnect. On a headline basis, LDO.MI changes hands at 12.1x LTM EV/EBITDA versus 17.0x for European defense peers. More importantly, when we strip out €5,376.6M of fair value embedded in Leonardo's equity-accounted strategic stakes (MBDA 25%, Hensoldt 22.8%, Avio 19.3%, Thales Alenia Space 33%, and ATR 50%) while conservatively deducting Leonardo DRS's 28.6% public minority at full Nasdaq market value (€2,390.4M) plus Telespazio NCI (€314.6M), investors are buying Leonardo's Core Consolidated Operating Business at just €30,750.8M Core EV — or 9.6x FY2027E Core Operating EBITDA. In our view, this ~40% core discount materially misprices Leonardo's superior revenue growth (+10.3% FY25–30E CAGR), accelerating double-digit ROS trajectory (10.0% FY26E → 12.2% FY30E), and rapid return to a €2.78B Net Cash balance sheet by FY2030E [ASSUMPTION]."
)

add_chart(
    "chart_02_relative_performance_peers.png",
    "2-Year Indexed Total Price Performance: Leonardo (LDO.MI) vs. European Defense Primes & EURO STOXX 50",
    "yfinance 2-year daily close series through 2026-11-27 (rebased to 100).",
)

add_h2("Four Key Market Debates — Where Our Variant View Diverges from Consensus")
add_bullet(
    "Debate 1 — Does the May 2026 Leadership Change Derail the 2024–2030 Industrial Plan? ",
    "Market Fear: Italy's MEF abruptly replaced transformative CEO Roberto Cingolani in May 2026, raising state-interference concerns. Our Variant View: Incoming CEO Lorenzo Mariani (35-year Leonardo/MBDA veteran, former Leonardo Co-GM and MBDA Italia MD) and Co-GM Gian Piero Cutillo (former Helicopters chief and Group CFO) represent unmatched internal operating continuity. In his first two quarters, Mariani raised FY2026 orders guidance twice to €29.5B, consolidated IDV smoothly at 11.2% ROS, and reaffirmed every 2030 margin and cash-conversion target. While we permanently penalize Leonardo's relative multiple by ~25% for sovereign governance (12.5x vs. 17.0x EU peers), the market's ~40% core discount over-penalizes execution risk."
)
add_bullet(
    "Debate 2 — Are FY2026–FY2030 Projections Achievable Above Legacy Industrial Plan Targets? ",
    "Market Fear: Consensus estimates have lagged the rapid pace of EU SAFE allocations and IDV/Raft M&A. Our Variant View: Leonardo's March 2026 Industrial Plan (€24.0B FY30E revenue) explicitly excluded both the €1.6B IDV acquisition (closed six days later on March 18, 2026) and DRS's $450M Raft LLC acquisition (closed November 30, 2026). As illustrated in Figure 3, our Base Case (€22.4B FY26E → €31.8B FY30E [ASSUMPTION]) sits modestly above 16-broker Q3 2026 consensus (~€28.9B FY30E) primarily because we fully incorporate IDV + Raft run-rates and €60.4B backlog monetization while assuming a conservative 1.15x book-to-bill from FY2027E onward."
)
add_bullet(
    "Debate 3 — Is the Conglomerate / Strategic JV Portfolio a Value Trap or Hidden SOTP Catalyst? ",
    "Market Fear: Equity-accounted affiliates distort consolidated margins and lack direct cash control. Our Variant View: Listed stakes in Hensoldt (26.355M shares = €2,193.3M MV vs. €657M book) and Avio (9.030M shares = €353.4M MV vs. €137M book) are liquid, mark-to-market assets, while 25%-owned MBDA remitted €209M in hard cash dividends to Leonardo in FY2025A alone. Crucially, Project Bromo (Airbus 35% / Leonardo 32.5% / Thales 32.5% Space JV under EU fast-track antitrust review as of October 2026) provides a tangible H1 2027 catalyst to unlock mid-triple-digit €M annual EBIT synergies and eliminate Thales Alenia Space drag."
)
add_bullet(
    "Debate 4 — Will IDV & Raft M&A Permanently Re-Lever the Balance Sheet? ",
    "Market Fear: Net Debt jumped from €1.01B (FY25A) to €3.33B (9M26A) after IDV, plus €413M for Raft in Q4. Our Variant View: Leonardo achieved its first-ever positive like-for-like 9M FOCF (+€22M ex-IDV) in 2026. Strong Q4 defense milestone collections reduce Net Debt to €2.41B (0.80x EBITDA) by YE26E, €1.47B (0.42x) by YE27E, and Net Cash of €2.78B by FY30E [ASSUMPTION] — preserving Moody's Baa2 Positive and S&P BBB Positive credit trajectories."
)

add_chart(
    "chart_17_guidance_vs_consensus_vs_model.png",
    "Forecast Benchmarking: Base Case Revenue vs. 16-Broker Consensus (Incl. IDV) & 2026–2030 Industrial Plan (Ex-IDV)",
    "Leonardo 16-Broker Consensus (Oct 9, 2026); 2026–2030 Industrial Plan (Mar 12, 2026); Equity Research Base Case Model [ASSUMPTION].",
)
add_chart(
    "chart_18_scenario_comparison_rev_ebita.png",
    "Bear / Base / Bull Scenario Matrix: FY2030E Revenue, EBITA ROS & Blended Target Share Price (€)",
    "Equity Research Scenarios Tab (20% Bear €47.00 / 60% Base €64.00 / 20% Bull €81.00; Expected Value = €64.00).",
)


# ===========================================================================
# SECTION 2: COMPANY OVERVIEW, HISTORY & GOVERNANCE
# ===========================================================================
add_h1("2. Company Overview, Strategic Evolution & Corporate Governance", page_break=True)

add_para(
    "Headquartered in Rome (Piazza Monte Grappa 4), Leonardo S.p.A. operates across 131 industrial facilities in 150 countries with 67,313 employees as of September 30, 2026 (up from 62,762 at year-end 2025: Italy 38,320; UK 9,362; United States 7,809; Poland 3,301; Rest of World 3,970, plus ~4,500 added via IDV and bolt-ons; targeting 75,500 employees by 2030). Annual R&D investment reached €3.0B in FY2025A (~15% of consolidated revenue, combining self-funded and customer-funded engineering), positioning Leonardo among Europe's highest-intensity defense technology innovators alongside Thales and BAE Systems (2025 Integrated Annual Report, pp. 12–19)."
)

add_h2("From Finmeccanica to European Multi-Domain Prime (1948–2026)")
add_para(
    "Founded on March 18, 1948 as Finmeccanica (the mechanical engineering holding of Italy's state agency IRI) and listed on Borsa Italiana in 1993, the group spent two decades assembling global defense assets — including AgustaWestland (1999–2004), 25% of MBDA (2001), the Space Alliance with Thales (2005), and U.S. defense electronics prime DRS Technologies ($5.2B, 2008). Following post-2011 European defense austerity and leveraged balance-sheet distress, management divested non-core rail and energy assets (AnsaldoBreda, Ansaldo STS, Ansaldo Energia), collapsed legacy subsidiaries into the 'One Company' operating model on January 1, 2016, and rebranded as Leonardo S.p.A. in 2017."
)
add_para(
    "Russia's February 2022 invasion of Ukraine catalyzed a structural inflection. Leonardo listed Leonardo DRS on Nasdaq via the November 2022 RADA merger (retaining 71.4% ownership today), acquired a 22.8% stake in German radar leader Hensoldt AG (now worth €2.19B vs. €657M book), launched a €1.8B cumulative procurement-efficiency program under its 2024–2028/2026–2030 Industrial Plans, and executed an extraordinary series of offensive M&A and pan-European alliances across 2025–2026 summarized in Table 2."
)

ms_rows = [
    ["Jan 14, 2025", "UAS Disposal to Fincantieri", "Divested Underwater Armaments for €446M cash proceeds (€283M capital gain); exited subscale munitions."],
    ["Feb 24, 2025", "LRMV 50/50 JV (Rheinmetall)", "Formed land defense JV in Rome/La Spezia targeting Italy's €23B+ Panther MBT & Lynx AICS fleet renewal."],
    ["Jun 16, 2025", "LBA Systems 50/50 JV (Baykar)", "Formed UAV joint venture in Italy pairing Baykar unmanned airframes with Leonardo sensors & NATO cert."],
    ["Jun 20, 2025", "GCAP Edgewing Systems (33.3%)", "Incorporated UK-based 6th-gen fighter JV with BAE Systems & Japan's JAIEC/MHI (2035 EIS) + G2E electronics."],
    ["Oct 23, 2025", "Project Bromo Space MoU", "Signed 3-way Space JV MoU (Airbus 35% / Leonardo 32.5% / Thales 32.5%; ~€6.5B rev; EU review Oct 2026)."],
    ["Nov 27, 2025", "Michelangelo Security Dome", "Unveiled multi-domain AI/HPC/MC5 air & missile defense architecture (€21B 10-year addressable pipeline)."],
    ["Mar 18, 2026", "Iveco Defence Vehicles (IDV)", "Acquired 100% of IDV & ASTRA for €1.6B cash (~€1.7B EV); added ~€6.0B backlog & 11.2% ROS in Q2–Q3 26."],
    ["Apr 30, 2026", "Zero-Trust Cyber Bolt-Ons", "Completed BeCrypt UK (€37M) following Axiomatics (€32M, Dec 25), SSH 24.55% (€20M, Oct 25) & GEM 35%."],
    ["May 7, 2026", "Board Renewal & New C-Suite", "Appointed Lorenzo Mariani (CEO), Gian Piero Cutillo (Co-GM), and Francesco Macrì (Chairman) for 2026–2028."],
    ["Nov 30, 2026", "DRS Closes Raft LLC ($450M)", "71.4%-owned DRS acquired U.S. defense AI & open-architecture mission software leader Raft LLC (€413M cash)."],
]
add_styled_table(
    ["Date", "Strategic Milestone", "Industrial & Financial Impact"],
    ms_rows,
    col_widths=[1.05, 1.95, 4.26],
    right_align_from=99,
    font_size=7.9,
    caption="Table 2: Transformational Strategic Milestones, M&A & European Alliances (January 2025 – November 2026)",
    source="Leonardo 2025 Integrated Annual Report; 2026–2030 Industrial Plan (Mar 12, 2026); H1 & 9M 2026 Releases; DRS Release (Nov 30, 2026).",
)

add_h2("Executive Leadership & Corporate Governance (2026–2028 Board Term)")
add_para(
    "Following the May 7, 2026 Annual General Meeting, Leonardo's executive leadership combines 35+ years of direct defense-program execution with seasoned financial stewardship:",
)
add_bullet(
    "Lorenzo Mariani — CEO & General Manager (Appointed May 7, 2026): ",
    "Born May 29, 1965 in Rome; 35-year veteran of Leonardo/Selex and MBDA. Led Land & Naval Defence Electronics (2016–2018), served as Group Chief Commercial Officer & CEO of Leonardo International (2018–2020), Executive Group Director Sales & MD of MBDA Italia (2020–2023 and 2025–2026), and Leonardo Co-General Manager & Director of Business Operations under Roberto Cingolani (2023–2025). Deep operational familiarity with Leonardo's divisions and European alliance partners minimizes transition risk."
)
add_bullet(
    "Giuseppe Aurilio — Chief Financial Officer (Appointed November 2025): ",
    "Economics graduate; former officer in Italy's Guardia di Finanza and former Ernst & Young auditor. Joined Leonardo in 2004 (22-year tenure), serving as CFO & COO of Telespazio S.p.A. (2018–2025) where he steered Telespazio's line-by-line IFRS consolidation and Project Bromo structuring. As Group CFO, Aurilio executed the €1.6B IDV acquisition within IG credit bounds and delivered Leonardo's first-ever positive LFL 9M FOCF (+€22M ex-IDV)."
)
add_bullet(
    "Gian Piero Cutillo — Co-General Manager (Appointed May 7, 2026): ",
    "Previously Managing Director of Leonardo's Helicopters division (2017–2026), expanding divisional revenues to €5.83B with >40% recurring CSS&T mix, and Group CFO of Leonardo/Finmeccanica (2012–2017). Provides dedicated industrial bandwidth alongside Mariani across 67,313 employees."
)
add_bullet(
    "Francesco Macrì — Chairman of the Board (Appointed May 7, 2026): ",
    "Born 1973, Law degree; former Chairman of Simtel Group (2022–2026), Estra S.p.A., and Vice President of Utilitalia. Leads non-executive Board oversight, institutional relations with Rome/NATO, and ESG governance (S&P Global ESG 83/100, MSCI A, CDP A, ~80% ESG-linked debt)."
)
add_para(
    "Sovereign Ownership & Golden Power: The Italian Ministry of Economy and Finance (MEF) holds 30.204% of share capital alongside institutional investors (~50.1%, led by Capital Research & Management at 5.06%) and retail holders (~19.4%). Article 5-bis caps non-state voting stakes at 3.0%, and Italy's Golden Power law (Decree-Law 21/2012) empowers Rome to veto any strategic divestiture or change of control — securing domestic defense funding alignment while precluding hostile M&A takeovers."
)


# ===========================================================================
# SECTION 3: OPERATING DIVISIONS, BACKLOG & PRODUCT ECOSYSTEM
# ===========================================================================
add_h1("3. Operating Divisions, Order Backlog & Product Ecosystem", page_break=True)

add_para(
    "Leonardo reports across six operating verticals (plus Other Activities and Inter-segment Eliminations) spanning Air, Land, Sea, Space, and Cyber. Every division benefits from a common digital backbone — anchored by the davinci-1 supercomputer and Michelangelo Security Dome multi-domain command architecture — and a high-margin Customer Support, Services & Training (CSS&T) aftermarket tail."
)

yrs_seg = ["FY2023A", "FY2024A", "FY2025A", "9M2026A", "FY2026E", "FY2027E", "FY2028E", "FY2030E"]
seg_rows = [
    ["Electronics Europe (incl. IDV Q2 26+)"] + [fmt_eur(SEG["ee"][y]) for y in yrs_seg],
    ["Leonardo DRS (U.S., 71.4% owned)"] + [fmt_eur(SEG["drs"][y]) for y in yrs_seg],
    ["Helicopters (AgustaWestland)"] + [fmt_eur(SEG["heli"][y]) for y in yrs_seg],
    ["Aircraft (Typhoon, F-35, M-346, GCAP)"] + [fmt_eur(SEG["aircraft"][y]) for y in yrs_seg],
    ["Aerostructures (B787, ATR, Airbus)"] + [fmt_eur(SEG["aerostruct"][y]) for y in yrs_seg],
    ["Space (Telespazio 67% consol.)"] + [fmt_eur(SEG["space"][y]) for y in yrs_seg],
    ["Cyber & Security Solutions"] + [fmt_eur(SEG["cyber"][y]) for y in yrs_seg],
    ["Other Activities & Eliminations"] + [fmt_eur(SEG["other"][y] + SEG["elims"][y]) for y in yrs_seg],
    ["Consolidated Group Revenues"] + [fmt_eur(SEG["total"][y]) for y in yrs_seg],
]
add_styled_table(
    ["Operating Division (€M)"] + yrs_seg,
    seg_rows,
    col_widths=[2.14] + [0.64] * 8,
    right_align_from=1,
    bold_rows={8},
    sub_rows={8},
    font_size=7.4,
    caption="Table 3: Consolidated Revenue by Operating Division (FY2023A–FY2030E, €M) [FY26E–FY30E: ASSUMPTION]",
    source="Leonardo Audited Integrated Annual Reports (FY2023–FY2025); 9M 2026 Press Release; Equity Research Revenue Model.",
)

add_chart(
    "chart_03_revenue_by_product_stacked_area.png",
    "Consolidated Revenue Mix by Operating Division (FY2021A–FY2030E, Stacked Area, €B)",
    "Leonardo Annual Reports (FY21–FY25); Equity Research Revenue Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_04_revenue_by_geography_stacked_bar.png",
    "Consolidated Revenue by Customer Geography (FY2021A–FY2030E, 4 Domestic Markets + Global Exports)",
    "Leonardo 2025 Integrated Report Geographic Note; Equity Research Revenue Model [FY26E–FY30E: ASSUMPTION].",
)

add_h2("Divisional Deep-Dives & Commercial Visibility")
add_bullet(
    "Defence Electronics & Security — Europe + IDV (€5,144M FY25A → €10,555M FY30E, +15.5% CAGR [ASSUMPTION]): ",
    "Leonardo's largest growth engine combines airborne AESA radars (Captor-E/ECRS Mk2), Praetorian EW suites, ATHENA naval combat systems, and KRONOS air-defense radars with newly acquired Iveco Defence Vehicles (IDV, closed March 18, 2026 for €1.6B cash). In Q2–Q3 2026 alone, IDV contributed €761M revenue at 11.2% ROS and €6.2B of protected-vehicle backlog (LMV 2 Lince, SuperAV 8x8, Centauro II, ASTRA trucks). Together with the 50/50 LRMV land-armor JV with Rheinmetall (Italy's €23B+ Panther/Lynx renewal), Electronics Europe scales beyond €10.5B by FY2030E."
)
add_bullet(
    "Leonardo DRS (NASDAQ: DRS, 71.4% Owned; €3,228M FY25A → €4,892M FY30E, +8.7% CAGR [ASSUMPTION]): ",
    "Operating under a DoD Special Security Agreement, DRS provides unmatched sovereign U.S. Pentagon access across Columbia-class nuclear submarine electric propulsion, infrared sensing, tactical radars (RADA), and M-SHORAD counter-UAS. Closing the $450M (€413M) all-cash acquisition of Raft LLC on November 30, 2026 adds high-margin defense AI, autonomous edge data fusion, and JADC2 mission software (~$50M PV tax benefit; Year 1 accretive to DRS adjusted EPS)."
)
add_bullet(
    "Helicopters (€5,833M FY25A → €7,487M FY30E, +5.1% CAGR [ASSUMPTION]): ",
    "Global #1 (~45%+ share) in commercial/dual-use intermediate twin-engine helicopters (AW139/AW169/AW189) plus military AW101, AW149, AW249 Fenice, MH-139A Grey Wolf, and TH-73A Thrasher. With >40% of revenues derived from annuity-like CSS&T aftermarket services, Helicopters anchors stable 9%–10% ROS and robust cash generation."
)
add_bullet(
    "Aircraft (€3,589M FY25A → €5,345M FY30E, +8.3% CAGR [ASSUMPTION]): ",
    "Highest-margin consolidated division (12.1% FY25A ROS; 12.6% 9M26A ROS). Driven by Eurofighter Tranche 4+/5 replenishment orders (Italy 24, Spain 25, Germany/export pipeline), sole European F-35 Final Assembly & Check-Out (Cameri FACO) and global wing production, M-346/IFTS pilot training, equal 33.3% co-ownership of GCAP Edgewing Systems (6th-gen fighter with BAE/MHI), and the 50/50 LBA Systems drone JV with Baykar."
)
add_bullet(
    "Aerostructures (€745M FY25A → €1,521M FY30E [ASSUMPTION]) — Turnaround Accelerating: ",
    "Sole-source supplier of Boeing 787 central composite fuselage barrels (Sections 44/46) and stabilizers plus ATR fuselages. B787 deliveries surged from 22 (FY22) → 39 (FY23) → 49 (FY24) → 71 (FY25) → 63 in 9M 2026 alone (+23.5% YoY), lifting 9M26 Aerostructures revenue +44.1% YoY to €735M and slashing EBITA losses 35% YoY to €(88)M. Management targets FY2028E EBITA breakeven alongside ongoing discussions for a strategic JV equity partner."
)
add_bullet(
    "Space (€1,007M → €2,016M) & Cyber (€798M → €1,632M) + Michelangelo Security Dome: ",
    "Space consolidates 67%-owned Telespazio (satellite services, Galileo/Copernicus ground ops) while preparing to merge satellite manufacturing (TAS 33%) into Project Bromo (Airbus 35% / Leonardo 32.5% / Thales 32.5%, ~€6.5B rev, EU antitrust fast-track Oct 2026). Cyber grew +16.4% YoY in 9M26A (7.9% ROS) bolstered by SSH, Axiomatics, and BeCrypt Zero-Trust bolt-ons. Unveiled Nov 27, 2025, Michelangelo — The Security Dome unifies Leonardo's radars, satellites, cyber, and MBDA interceptors into a €21B 10-year European air/missile defense opportunity."
)

add_chart(
    "chart_06_orders_backlog_book_to_bill.png",
    "Commercial Visibility: Record €60.4B Order Backlog, Annual New Orders & Book-to-Bill Ratio (FY2021A–FY2030E)",
    "Leonardo Annual Reports & 9M 2026 Press Release (Nov 5, 2026); Equity Research Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_08_segment_ebita_ros_2025_vs_9m26.png",
    "Divisional Return on Sales (EBITA ROS %): 9M 2026A vs. 9M 2025A & FY2025A Benchmarks",
    "Leonardo FY2025 Integrated Annual Report & 9M 2026 Results Presentation (Nov 5, 2026).",
)
add_chart(
    "chart_09_aerostructures_turnaround.png",
    "Aerostructures Inflection: Revenue Recovery, EBITA Loss Reduction Toward FY2028E Breakeven & B787 Deliveries",
    "Leonardo Annual Reports (FY22–FY25) & 9M 2026 Presentation (p. 11); Equity Research Model [FY26E–FY28E: ASSUMPTION].",
)


# ===========================================================================
# SECTION 4: INDUSTRY LANDSCAPE, REARMAMENT MACRO & TAM SIZING
# ===========================================================================
add_h1("4. Industry Overview, European Rearmament Supercycle & TAM Sizing", page_break=True)

add_para(
    "European defense spending has shifted permanently from post-Cold War peace dividends to structural multi-decade force reconstitution. Two landmark 2025 policy commitments — the NATO Hague Summit's June 25, 2025 pledge lifting defense-and-security targets to 5.0% of GDP by 2035 (3.5% core military + 1.5% security/cyber/infrastructure) and the European Commission's €800B ReArm Europe / Readiness 2030 framework (including the €150B SAFE common-debt procurement facility, of which €129B was allocated by October 2026) — have institutionalized sustained budget expansion. According to European Defence Agency (EDA) data, EU-27 defense expenditure rose from €214B in 2021 to €343B in 2024 and €381B in 2025 (+15.5% 4Y CAGR), with hardware procurement and R&D surging to ~32% of outlays. Crucially, SAFE's strict 65% European-content rules channel joint procurement directly toward pan-European alliances — MBDA, LRMV, GCAP, Project Bromo, and Michelangelo — where Leonardo sits at the industrial nexus."
)

add_chart(
    "chart_16_eu_defense_rearmament_backdrop.png",
    "European Rearmament Backdrop: EU-27 Defense Expenditure Trajectory & ReArm Europe / NATO 5% Policy Shift",
    "European Defence Agency (EDA) Defense Data (2021–2025); European Commission Readiness 2030 / SAFE; NATO Hague Summit (June 2025).",
)

tam_rows = [
    ["Cyber & Security Solutions", "€2,255B", "€225.5B", "+15.2%", "€0.80B", "~0.4%", "EU NIS2, Zero-Trust (SSH/Axiomatics/BeCrypt), AI SOCs"],
    ["Defence Electronics & Land", "€2,160B", "€216.0B", "+3.4%", "€8.37B", "~3.9%", "Michelangelo Dome (€21B), IDV + LRMV armor, DRS Raft AI"],
    ["Aerostructures", "€1,900B", "€190.0B", "+5.8%", "€0.75B", "~0.4%", "Boeing 787 ramp (→10/mo), ATR regional turboprop recovery"],
    ["Space (Services & Mfg.)", "€1,784B", "€178.4B", "+5.5%", "€1.01B", "~0.6%", "EU IRIS² sovereign satcom, Project Bromo consolidation"],
    ["Military Aircraft", "€1,010B", "€101.0B", "+9.9%", "€3.59B", "~3.6%", "Eurofighter Tranche 4+/5, F-35 Europe, M-346, GCAP, LBA"],
    ["Helicopters (Def €125B / Civ €61B)", "€186B", "€18.6B", "+1.3%", "€5.83B", "~31.3%", "AW139/169/189 dual-use dominance, AW249/AW149, CSS&T"],
    ["Total 2025–2034 Cumulative TAM", "€9,295B", "€929.5B", "~6.8% Wtd.", "€19.50B", "~2.1%", "Base Case FY30E €31.8B requires <1.3% incremental share"],
]
add_styled_table(
    ["Operating Vertical", "10Y TAM", "Avg/Yr", "CAGR", "FY25 Rev", "Share", "Primary Secular Growth Catalysts"],
    tam_rows,
    col_widths=[1.62, 0.68, 0.66, 0.66, 0.64, 0.56, 2.44],
    right_align_from=1,
    bold_rows={6},
    sub_rows={6},
    font_size=7.4,
    caption="Table 4: Official 2025–2034 Cumulative Total Addressable Market (€9.3 Trillion) by Operating Vertical",
    source="Leonardo 2025 Integrated Annual Report (Strategic Market Analysis, pp. 32–41, citing Jane's, Teal Group, Euroconsult, Gartner).",
)

add_chart(
    "chart_15_tam_addressable_markets.png",
    "2025–2034 Cumulative Addressable Markets (€9.3T Total) & Projected 10-Year Growth CAGRs by Vertical",
    "Leonardo 2025 Integrated Annual Report (pp. 32–41); Equity Research Analysis.",
)

add_h2("Competitive Moat & Positioning vs. Global Defense Primes")
add_para(
    "Leonardo enjoys a 'Wide — Strengthening' economic moat rooted in classified sovereign security clearances, 20-to-35-year program lock-in, and an irreplaceable diplomatic footprint bridging the United States (DRS), United Kingdom (Yeovil/Edinburgh/GCAP), Italy (MEF), Germany (Hensoldt/LRMV), France (MBDA/Project Bromo), and Turkey (Baykar). No other European prime commands dual sovereign access to both the U.S. Pentagon and EU SAFE joint-procurement frameworks simultaneously. While historical operating margins trailed Thales (HO.PA) and BAE Systems (BA.L) due to Aerostructures losses, Leonardo's core defense divisions (Electronics Europe, DRS, Aircraft) already operate at 10.6%–13.7% ROS — fully competitive with tier-1 European peers."
)


# ===========================================================================
# SECTION 5: COMPREHENSIVE FINANCIAL ANALYSIS & 3-STATEMENT MODEL
# ===========================================================================
add_h1("5. Financial Performance & Integrated 3-Statement Projections (FY2021A–FY2030E)", page_break=True)

add_para(
    "Our integrated 9-tab EU-IFRS financial model (LDOF.MI_Financial_Model_2026-11-30.xlsx; 1,551 live Excel formulas, 0 errors, exact 0.00 balance-sheet and cash-flow checks across Bear/Base/Bull scenarios) reconciles audited historicals from FY2021A through 9M 2026A and models full-year projections from FY2026E through FY2030E. Critically, we separate GAAP/IFRS EBIT from management EBITA and strictly expense IFRS 2 Share-Based Compensation (€49M in FY2025A, modeled at ~0.26% of revenue) inside operating costs and DCF Unlevered Free Cash Flow."
)

yrs_fin = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

is_rows = [
    ["Consolidated Revenues"] + [fmt_eur(IS["rev"][y]) for y in yrs_fin],
    ["  YoY Revenue Growth (%)"] + ["n.a." if y == "FY2021A" else fmt_pct(IS["rev_gr"][y], 1, True) for y in yrs_fin],
    ["Core Consolidated EBITDA (Excl. JVs)"] + [fmt_eur(IS["ebitda_core"][y]) for y in yrs_fin],
    ["Strategic JV Equity Income (MBDA/HAG/TAS)"] + [fmt_eur(IS["jv_inc"][y]) for y in yrs_fin],
    ["Consolidated EBITDA (Incl. JVs)"] + [fmt_eur(IS["ebitda"][y]) for y in yrs_fin],
    ["Regular Depreciation & Amortization"] + [fmt_eur(IS["da_reg"][y]) for y in yrs_fin],
    ["Consolidated EBITA (Mgmt. KPI)"] + [fmt_eur(IS["ebita"][y]) for y in yrs_fin],
    ["  Return on Sales (EBITA ROS %)"] + [fmt_pct(IS["ros"][y], 1) for y in yrs_fin],
    ["Consolidated EBIT (IFRS, Excl. Non-Op)"] + [fmt_eur(IS["ebit"][y]) for y in yrs_fin],
    ["  IFRS EBIT Margin (%)"] + [fmt_pct(IS["ebit_m"][y], 1) for y in yrs_fin],
    ["Net Financial Income / (Expense)"] + [fmt_eur(IS["fin"][y]) for y in yrs_fin],
    ["Earnings Before Taxes (EBT)"] + [fmt_eur(IS["ebt"][y]) for y in yrs_fin],
    ["Income Taxes (26.5%–27.0% FY26E–30E)"] + [fmt_eur(IS["tax"][y]) for y in yrs_fin],
    ["Total Net Income (Incl. Discont. Ops)"] + [fmt_eur(IS["ni_tot"][y]) for y in yrs_fin],
    ["Non-Controlling Interests (DRS + Telesp.)"] + [fmt_eur(IS["nci"][y]) for y in yrs_fin],
    ["Parent Net Income (Reported IFRS)"] + [fmt_eur(IS["ni_par"][y]) for y in yrs_fin],
    ["Parent Adjusted Net Income (Core)"] + [fmt_eur(IS["ni_adj_par"][y]) for y in yrs_fin],
    ["Reported Diluted EPS (€/sh)"] + [f"€{IS['eps'][y]:.2f}" for y in yrs_fin],
    ["Adjusted Diluted EPS (€/sh)"] + [f"€{IS['eps_adj'][y]:.2f}" for y in yrs_fin],
    ["Dividend per Share (€/sh)"] + [f"€{IS['dps'][y]:.2f}" for y in yrs_fin],
]
add_styled_table(
    ["Income Statement (€M, except EPS/DPS)"] + yrs_fin,
    is_rows,
    col_widths=[1.86] + [0.54] * 10,
    right_align_from=1,
    bold_rows={0, 4, 6, 8, 15, 16, 18},
    sub_rows={6, 16},
    font_size=6.8,
    caption="Table 5: Consolidated Income Statement — Historical (FY2021A–FY2025A) & Base Case Projections (FY2026E–FY2030E) [ASSUMPTION]",
    source="Leonardo Audited Annual Reports (FY2021–FY2025); Equity Research Income Statement Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx).",
)

add_chart(
    "chart_05_revenue_growth_trajectory.png",
    "Consolidated Revenue Trajectory (€B) & YoY Growth Rate (FY2021A–FY2030E; +10.3% FY25–30E CAGR)",
    "Leonardo Annual Reports (FY21–FY25); Equity Research Financial Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_07_ebita_ebit_margin_expansion.png",
    "Operating Margin Inflection: Consolidated EBITA, IFRS EBIT & Return on Sales Expansion (7.9% → 12.2%)",
    "Leonardo Annual Reports (FY21–FY25); Equity Research Financial Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_14_quarterly_seasonality_momentum.png",
    "Quarterly Operational Acceleration: Revenue, EBITA & ROS Expansion (Q1 2025 – Q3 2026)",
    "Leonardo Quarterly & 9M 2026 Financial Releases (2025–2026).",
)
add_chart(
    "chart_10_eps_and_dividend_growth.png",
    "Shareholder Compounding: Adjusted & Reported Diluted EPS vs. Progressive Dividend per Share (FY2021A–FY2030E)",
    "Leonardo Annual Reports (FY21–FY25); Equity Research Model [FY26E–FY30E: ASSUMPTION].",
)

add_h2("Cash Flow Generation, FOCF Conversion & Post-M&A Deleveraging")
add_para(
    "A cornerstone of Leonardo's re-rating is the structural step-change in cash conversion. Between FY2021A and FY2025A, Management Free Operating Cash Flow (FOCF = CFO − CapEx + Strategic JV Dividends Received) nearly quintupled from €209M (18.6% EBITA conversion) to €1,011M (57.7% conversion). In 9M 2026A, Leonardo posted its first-ever positive like-for-like 9M FOCF (+€22M excluding -€90M IDV seasonality; reported -€68M vs. -€426M in 9M 2025A). Although FY2026E reflects €2,083M of strategic M&A cash outflows (IDV €1.6B + Raft LLC €413M + GEM/BeCrypt €70M) and rising cash taxes upon Italian NOL exhaustion (26.5%–27.0% rate), we project Management FOCF expanding steadily to €1,143M (FY26E), €1,439M (FY27E), and €2,424M by FY2030E (62.5% conversion [ASSUMPTION])."
)

cf_rows = [
    ["Cash Flow from Operations (CFO)"] + [fmt_eur(CF["cfo"][y]) for y in yrs_fin],
    ["Capital Expenditures (PP&E + Intangibles)"] + [fmt_eur(CF["capex"][y]) for y in yrs_fin],
    ["Standard Free Cash Flow (CFO − CapEx)"] + [fmt_eur(CF["fcf"][y]) for y in yrs_fin],
    ["Strategic JV Dividends Received"] + [fmt_eur(CF["div_rec"][y]) for y in yrs_fin],
    ["Management Free Operating Cash Flow (FOCF)"] + [fmt_eur(CF["focf"][y]) for y in yrs_fin],
    ["  FOCF / EBITA Conversion (%)"] + [fmt_pct(CF["focf_conv"][y], 1) for y in yrs_fin],
    ["Net M&A & Disposals (UAS / IDV / Raft)"] + [fmt_eur(CF["ma"][y]) for y in yrs_fin],
    ["Cash Flow from Investing (CFI)"] + [fmt_eur(CF["cfi"][y]) for y in yrs_fin],
    ["Cash Flow from Financing (CFF)"] + [fmt_eur(CF["cff"][y]) for y in yrs_fin],
    ["Ending Cash & Cash Equivalents"] + [fmt_eur(CF["end_cash"][y]) for y in yrs_fin],
]
add_styled_table(
    ["Cash Flow Statement (€M)"] + yrs_fin,
    cf_rows,
    col_widths=[1.86] + [0.54] * 10,
    right_align_from=1,
    bold_rows={0, 2, 4, 9},
    sub_rows={4},
    font_size=6.8,
    caption="Table 6: Consolidated Cash Flow Statement & FOCF Conversion Schedule (FY2021A–FY2030E, €M) [FY26E–FY30E: ASSUMPTION]",
    source="Leonardo Audited Annual Reports (FY2021–FY2025); Equity Research Cash Flow Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx).",
)

bs_rows = [
    ["Cash & Cash Equivalents"] + [fmt_eur(BS["cash"][y]) for y in yrs_fin],
    ["Total Assets"] + [fmt_eur(BS["total_assets"][y]) for y in yrs_fin],
    ["Total Gross Debt (IFRS Borrowings + Leases)"] + [fmt_eur(BS["gross_debt"][y]) for y in yrs_fin],
    ["Total Liabilities"] + [fmt_eur(BS["total_liab"][y]) for y in yrs_fin],
    ["Shareholders' Equity (Parent)"] + [fmt_eur(BS["parent_eq"][y]) for y in yrs_fin],
    ["Non-Controlling Interests (Book Equity)"] + [fmt_eur(BS["nci_eq"][y]) for y in yrs_fin],
    ["Total Equity"] + [fmt_eur(BS["total_eq"][y]) for y in yrs_fin],
    ["Group Net Debt / (Net Cash)"] + [fmt_eur(BS["net_debt"][y]) for y in yrs_fin],
    ["Group Net Debt / EBITDA (x)"] + [f"{BS['nd_ebitda'][y]:.2f}x" for y in yrs_fin],
    ["Current Ratio (x)"] + [f"{BS['cur_rat'][y]:.2f}x" for y in yrs_fin],
]
add_styled_table(
    ["Balance Sheet & Credit Summary (€M)"] + yrs_fin,
    bs_rows,
    col_widths=[1.86] + [0.54] * 10,
    right_align_from=1,
    bold_rows={1, 2, 6, 7, 8},
    sub_rows={7},
    font_size=6.8,
    caption="Table 7: Consolidated Balance Sheet & Leverage Trajectory (FY2021A–FY2030E, €M; BS Check = 0.00 All Years) [FY26E–FY30E: ASSUMPTION]",
    source="Leonardo Audited Annual Reports (FY2021–FY2025); Equity Research Balance Sheet Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx).",
)

add_chart(
    "chart_11_cfo_fcf_focf_conversion.png",
    "Cash Flow Generation: CFO, Standard FCF & Management FOCF Conversion Ratio (FY2021A–FY2030E)",
    "Leonardo Annual Reports (FY21–FY25); Equity Research Cash Flow Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_12_net_debt_deleveraging.png",
    "Balance Sheet Deleveraging: Post-IDV/Raft Net Debt Trajectory to €2.78B Net Cash by FY2030E",
    "Leonardo Annual Reports & 9M 2026 Press Release; Equity Research Balance Sheet Model [FY26E–FY30E: ASSUMPTION].",
)
add_chart(
    "chart_13_debt_maturity_and_liquidity.png",
    "Investment-Grade Liquidity & Debt Maturity Profile (€4.3B Available Liquidity as of September 30, 2026)",
    "Leonardo 9M 2026 Results Presentation (p. 15, Nov 5, 2026); Moody's Baa2 Pos / S&P BBB Pos / Fitch BBB Stable.",
)


# ===========================================================================
# SECTION 6: INSTITUTIONAL VALUATION ANALYSIS
# ===========================================================================
add_h1("6. Valuation Analysis — Blended Target Price €64.00 (+22.7%, BUY)", page_break=True)

add_para(
    "We value Leonardo S.p.A. natively in EUR using a disciplined three-methodology institutional blend: 50% Discounted Cash Flow (Perpetuity Growth on Core Consolidated UFCF, WACC 7.55%, g 2.50%), 30% Trading Comps on Core EV / FY2027E Core Operating EBITDA (12.5x Base, reflecting a 26% structural conglomerate/governance discount to European defense primes at 17.0x), and 20% Trading Comps on FY2027E Adjusted Parent P/E (20.0x Base vs. 21.2x EU median). We assign 0% weight to Precedent M&A multiples (because Italy's 30.204% MEF stake and Golden Power law prevent a takeover) and use a 11.5x FY2030E Core EBITDA Exit-Multiple DCF (€72.46/share) as an independent terminal-value cross-check."
)

vm_rows = [
    ["DCF Analysis (Perpetuity Growth, WACC 7.55%, g 2.50%)", "€55.10", "€65.53", "€81.10", "50%", "€32.77"],
    ["Trading Comps — Core EV / FY2027E EBITDA (11.0x–14.0x)", "€59.91", "€68.24", "€76.56", "30%", "€20.47"],
    ["Trading Comps — FY2027E Adjusted P/E (18.0x–22.0x)", "€50.54", "€56.16", "€61.77", "20%", "€11.23"],
    ["Blended 12-Month Target Price (Unrounded → Rounded)", "€55.63", "€64.47 → €64.00", "€75.87", "100%", "€64.47"],
    ["Cross-Check: DCF Exit Multiple (10.5x–12.5x FY30E Core EBITDA)", "€65.61", "€72.46", "€79.60", "0%", "—"],
    ["Cross-Check: Precedent M&A (13.5x–16.5x LTM; MEF Blocks Bid)", "€60.61", "€67.47", "€74.33", "0%", "—"],
]
add_styled_table(
    ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Wtd. Base"],
    vm_rows,
    col_widths=[3.10, 0.80, 1.16, 0.80, 0.60, 0.80],
    right_align_from=1,
    bold_rows={3},
    sub_rows={3},
    font_size=7.8,
    caption="Table 8: Valuation Methodology Reconciliation & 12-Month Target Price Derivation (EUR per Share) [ASSUMPTION]",
    source="Equity Research Valuation Summary Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx); Spot €52.18 (2026-11-27).",
)

add_chart(
    "chart_32_valuation_football_field.png",
    "Valuation Football Field Summary — DCF, Trading Comps, Cross-Checks & Blended Target Price (€64.00)",
    "Equity Research Valuation Summary Tab (Spot €52.18 on 2026-11-27; Blended Target €64.00, +22.7% BUY).",
)

add_h2("EUR Gross-Capitalization WACC Build (7.55%)")
wacc_rows = [
    ["Risk-Free Rate (Rf)", "3.50%", "German 10Y Bund (~3.30% Nov 2026) + 20 bps blended Italy sovereign weight (10Y BTP ~4.30%)."],
    ["Forward Equity Beta (β)", "0.85", "[ASSUMPTION] Raw 5Y yfinance beta (0.38; Blume 0.58) depressed by rate-hike defense decorrelation."],
    ["Eurozone Equity Risk Premium (ERP)", "5.50%", "[ASSUMPTION] Damodaran mature Eurozone / Italy-blended ERP (November 2026)."],
    ["Cost of Equity (Ke = Rf + β × ERP)", "8.18%", "3.50% + 0.85 × 5.50% = 8.175%."],
    ["Pre-Tax Cost of Debt (Kd)", "4.60%", "[ASSUMPTION] Investment Grade BBB/Baa2 EUR marginal yield (Bund + 130 bps; Moody's Baa2 Pos)."],
    ["Marginal Tax Rate (T)", "27.00%", "Italian IRES 24.0% + IRAP & international blended statutory rate (NOLs exhausted FY2026)."],
    ["After-Tax Cost of Debt (Kd × (1−T))", "3.36%", "4.60% × (1 − 27.00%) = 3.358%."],
    ["Gross Cap Weights (E / D / P)", "87.11% / 12.89% / 0.00%", "Market Cap €30,097.4M + Gross Debt €4,452.0M + Preferred €0.0M = €34,549.4M (NCI excluded)."],
    ["EUR Weighted Average Cost of Capital", "7.55%", "87.11% × 8.175% + 12.89% × 3.358% = 7.554% (Gross-Cap institutional standard)."],
]
add_styled_table(
    ["WACC Component", "Value", "Methodology & Primary Citation"],
    wacc_rows,
    col_widths=[1.95, 1.35, 3.96],
    right_align_from=99,
    bold_rows={3, 6, 8},
    sub_rows={8},
    font_size=7.8,
    caption="Table 9: EUR Gross-Capitalization WACC Build (Zero NCI in Parent WACC)",
    source="Equity Research WACC Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx); Market data as of 2026-11-27.",
)

add_chart(
    "chart_25_wacc_components.png",
    "EUR WACC Component Build: Cost of Equity (8.18%), After-Tax Debt (3.36%) & Gross Capitalization Weights",
    "Equity Research WACC Tab (Rf 3.50%, Beta 0.85, ERP 5.50%, Kd 4.60%, Tax 27.0%, Gross Cap E/D 87.1%/12.9%).",
)

add_h2("Zero Double-Counting DCF Architecture & Complete EV-to-Equity SOTP Bridge")
add_para(
    "A critical analytical pitfall in covering Leonardo is double-counting equity-accounted JVs (MBDA, Hensoldt, Avio, TAS, ATR) or under-deducting Leonardo DRS's 28.6% public minority at book value rather than market value. Our DCF eliminates both errors completely: (1) we strip 100% of Strategic JV Equity Income out of Consolidated EBIT to compute Core Consolidated Operating EBIT and exclude JV dividends from Core UFCF; (2) we strictly expense IFRS 2 SBC inside UFCF; (3) we add Strategic Equity Investments at €5,376.6M Fair Value in the EV-to-Equity bridge; and (4) we deduct Non-Controlling Interests at €2,705.0M Market Value (DRS 28.6% float at $34.16 / EURUSD 1.0897 = €2,390.4M + Telespazio 33% book €314.6M)."
)

dcf_rows = [
    ["Consolidated Revenues"] + [fmt_eur(x) for x in DCF["rev"]] + [fmt_eur(sum(DCF["rev"]))],
    ["Core Consolidated Operating EBIT (Excl. JVs)"] + [fmt_eur(x) for x in DCF["ebit_core"]] + [fmt_eur(sum(DCF["ebit_core"]))],
    ["Less: Cash Taxes on Core EBIT (26.5%–27.0%)"] + [fmt_eur(DCF["nopat"][i] - DCF["ebit_core"][i]) for i in range(5)] + [fmt_eur(sum(DCF["nopat"][i] - DCF["ebit_core"][i] for i in range(5)))],
    ["Net Operating Profit After Tax (NOPAT)"] + [fmt_eur(x) for x in DCF["nopat"]] + [fmt_eur(sum(DCF["nopat"]))],
    ["Plus: Total D&A (Incl. PPA & ROU)"] + [fmt_eur(x) for x in DCF["da"]] + [fmt_eur(sum(DCF["da"]))],
    ["Less: Capital Expenditures (5.0% → 4.3% Rev)"] + [fmt_eur(x) for x in DCF["capex"]] + [fmt_eur(sum(DCF["capex"]))],
    ["Plus / (Less): Change in Net Working Capital"] + [fmt_eur(x) for x in DCF["nwc"]] + [fmt_eur(sum(DCF["nwc"]))],
    ["Unlevered Free Cash Flow (Core UFCF)"] + [fmt_eur(x) for x in DCF["ufcf"]] + [fmt_eur(sum(DCF["ufcf"]))],
    ["Mid-Year Discount Period (t − 0.5)"] + ["0.5", "1.5", "2.5", "3.5", "4.5", "—"],
    ["PV of Explicit Core UFCF (@ 7.55% WACC)"] + [fmt_eur(x) for x in DCF["pv_ufcf_yr"]] + [fmt_eur(DCF["pv_ufcf"])],
    ["Memo: Core Consolidated EBITDA (Excl. JVs)"] + [fmt_eur(x) for x in DCF["ebitda_core"]] + [fmt_eur(sum(DCF["ebitda_core"]))],
]
add_styled_table(
    ["Core Operating DCF Schedule (€M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"],
    dcf_rows,
    col_widths=[2.64, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77],
    right_align_from=1,
    bold_rows={1, 3, 7, 9},
    sub_rows={7, 9},
    font_size=7.6,
    caption="Table 10: Core Consolidated Unlevered Free Cash Flow (UFCF) Projection (Excl. JVs; SBC Expensed) [ASSUMPTION]",
    source="Equity Research DCF Tab (LDOF.MI_Financial_Model_2026-11-30.xlsx).",
)

jv_rows = [
    ["MBDA Group (European Missile Champion)", "25.0%", "€510.0M", "€2,300.0M", "+€1,790.0M", "16.0x FY25A net profit share (€144M; €209M FY25 div)"],
    ["Hensoldt AG (XETRA: HAG.DE — 26.355M sh)", "22.8%", "€657.0M", "€2,193.3M", "+€1,536.3M", "Mark-to-market @ €83.22 (2026-11-27 close)"],
    ["Avio S.p.A. (BIT: AVIO.MI — 9.030M sh)", "19.3%", "€137.0M", "€353.4M", "+€216.4M", "Mark-to-market @ €39.13 (2026-11-27 close)"],
    ["Thales Alenia Space (Project Bromo 2027)", "33.0%", "€229.0M", "€229.0M", "€0.0M", "Carried conservatively at IFRS book pending Bromo"],
    ["GIE ATR (50%), SSH, LRMV, LBA & Other", "Various", "€301.0M", "€301.0M", "€0.0M", "Carried conservatively at IFRS book value"],
    ["Total Strategic Equity Investments (Add)", "—", "€1,834.0M", "€5,376.6M", "+€3,542.6M", "+€6.14/sh unrealized value above IFRS book"],
    ["Less: Leonardo DRS Public Minority (NCI)", "28.6%", "(€917.4M)", "(€2,390.4M)", "(€1,473.0M)", "Nasdaq MV ($34.16 / EURUSD 1.0897) full deduction"],
    ["Less: Telespazio (33%) & Other NCI", "33.0%", "(€314.6M)", "(€314.6M)", "€0.0M", "Carried at 9M 2026A IFRS book NCI"],
    ["Net SOTP Adjustment (JVs Less MV NCI)", "—", "+€602.0M", "+€2,671.6M", "+€2,069.6M", "+€4.63/sh net positive SOTP value contribution"],
]
add_styled_table(
    ["Affiliate / Minority Component", "Stake", "IFRS Book", "Fair / Mkt Val", "Unrealized Δ", "Valuation Basis & Filing Citation"],
    jv_rows,
    col_widths=[1.88, 0.56, 0.74, 0.84, 0.82, 2.42],
    right_align_from=1,
    bold_rows={5, 8},
    sub_rows={5, 8},
    font_size=7.3,
    caption="Table 11: Strategic Equity Investments Fair Value & Market-Value NCI Bridge (Zero Double-Counting)",
    source="Leonardo 2025 Integrated Report Note 12 (p. 211 exact share counts); 9M 2026 Press Release; yfinance closes (2026-11-27).",
)

add_para(
    "Terminal Value & Concentration Disclosure: Discounting explicit Core UFCF at mid-year periods (0.5–4.5) yields PV of Explicit UFCF of €6,612.5M (17.2% of Core EV). Applying our 2.50% perpetuity growth rate to FY2030E Core UFCF (€2,179.0M) produces an undiscounted Terminal Value of €44,189.0M and PV of Terminal Value of €31,841.2M (82.8% of Core EV), summing to Implied Core EV of €38,453.6M. Deducting 9M 2026A Gross Debt (€4,452.0M) and Market-Value NCI (€2,705.0M) while adding Cash & Current Financial Receivables (€1,127.0M; exact €3,325.0M Net Debt) and Strategic JVs (€5,376.6M) yields Implied Equity Value of €37,800.2M — or €65.53/share (+25.6% upside). We transparently flag that Terminal Value represents 82.8% of Core EV (above the 50%–70% mature-company diagnostic band); rather than artificially adjusting WACC or g, we note this reflects Leonardo's early rearmament growth-CapEx wave (€6.25B cumulative FY26E–30E), FY2026 Italian NOL exhaustion, and Aerostructures turning positive in FY2028E. Importantly, our perpetuity TV implies a highly conservative exit multiple of just 9.85x FY2030E Core EBITDA — well below our 11.5x exit-multiple cross-check (€72.46/share, discounted strictly at end-of-year t=5.0, implying g=3.19%) and current 17.0x European peer multiples."
)

add_chart(
    "chart_19_strategic_jv_hidden_value.png",
    "Hidden SOTP Value Unlock: Strategic Equity Investments Fair Value (€5.38B) vs. IFRS Book Value (€1.83B)",
    "Leonardo 2025 IR Note 12 (exact HAG.DE & AVIO.MI share counts); yfinance 2026-11-27 closes; MBDA @ 16.0x FY25A earnings.",
)
add_chart(
    "chart_20_ev_to_equity_waterfall.png",
    "Base Case DCF Enterprise-to-Equity Value Waterfall (€38.5B Core EV → €37.8B Equity = €65.53/Share)",
    "Equity Research DCF Tab (WACC 7.55%, g 2.50%, 576.80M Diluted Shares; Zero Double-Counting Bridge).",
)

# 5x5 Sensitivity Table
sens_headers = ["WACC \\ Terminal g"] + [f"{g*100:.2f}%" for g in DCF["g_axes"]]
sens_rows = []
for i, w in enumerate(DCF["wacc_axes"]):
    lbl = f"{w*100:.2f}% (Base)" if i == 2 else f"{w*100:.2f}%"
    row_vals = [lbl]
    for j, v in enumerate(DCF["sens_wacc_g"][i]):
        row_vals.append(f"[€{v:.2f}]" if (i == 2 and j == 2) else f"€{v:.2f}")
    sens_rows.append(row_vals)
add_styled_table(
    sens_headers,
    sens_rows,
    col_widths=[1.76] + [1.10] * 5,
    right_align_from=1,
    bold_rows={2},
    sub_rows={2},
    font_size=8.0,
    caption="Table 12: Live-Formula 5×5 DCF Sensitivity Matrix — Implied Share Price (€) by WACC × Terminal Growth (g)",
    source="Equity Research DCF Tab (Live SUMPRODUCT 5×5 Grid; Center Cell = €65.53 Base DCF, zero What-If Data Tables).",
)

add_chart(
    "chart_28_dcf_sensitivity_heatmap.png",
    "DCF 5×5 Implied Share Price (€) Sensitivity Heatmap Across WACC (6.55%–8.55%) & Terminal Growth (1.50%–3.50%)",
    "Equity Research DCF Model (Spot €52.18; Base Center Cell €65.53).",
)

add_h2("Comparable Company Analysis (12 Global & European Defense Primes)")
comp_rows = []
for p in M["comps"]:
    comp_rows.append([
        p["name"].replace(" (Subject — Headline EV Basis)", " (Headline EV)").replace(" (Core Operating EV Excl. Strategic JVs)", " (Core EV FY27E)"),
        p["ticker"],
        f"€{p['mcap']/1000:.1f}B",
        f"€{p['ev']/1000:.1f}B",
        f"€{p['rev']/1000:.1f}B",
        f"{p['ebitda_m']*100:.1f}%",
        f"{p['ev_rev']:.2f}x",
        f"{p['ev_ebitda']:.1f}x",
        f"{p['fwd_pe']:.1f}x",
    ])
# Insert EU Median & Global Median before last two Leonardo rows
eu_m = M["comps_stats"]["eu_median"]
gl_m = M["comps_stats"]["all_median"]
comp_table_rows = (
    comp_rows[:12]
    + [["EU Defense Median (8 Peers)", "—", "—", "—", "—", "13.1%", f"{eu_m['ev_rev']:.2f}x", f"{eu_m['ev_ebitda']:.1f}x", f"{eu_m['fwd_pe']:.1f}x"]]
    + [["Global Defense Median (12 Peers)", "—", "—", "—", "—", "13.1%", f"{gl_m['ev_rev']:.2f}x", f"{gl_m['ev_ebitda']:.1f}x", f"{gl_m['fwd_pe']:.1f}x"]]
    + comp_rows[12:]
)
add_styled_table(
    ["Company", "Ticker", "Mkt Cap", "EV (€B)", "Rev (€B)", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
    comp_table_rows,
    col_widths=[2.12, 0.68, 0.64, 0.64, 0.64, 0.62, 0.60, 0.68, 0.64],
    right_align_from=2,
    bold_rows={12, 13, 14, 15},
    sub_rows={12, 15},
    font_size=7.3,
    caption="Table 13: Comparable Company Valuation Spread — 8 European & 4 U.S. Defense Primes (EUR Standardized)",
    source="yfinance live closes (2026-11-27/30; EURUSD=1.0897, EURGBP=0.8346, EURSEK=11.2050); Equity Research Comparable Companies Tab.",
)

add_chart(
    "chart_30_peer_valuation_multiples.png",
    "Peer Valuation Multiples: LTM EV/EBITDA & Forward P/E vs. 12 Global & European Defense Primes",
    "yfinance live market data (2026-11-27/30); Orange = Leonardo (LDO.MI Headline EV), Navy = EU Primes, Light Blue = US Primes.",
)

scen_rows = [
    ["Bear Case (Case 1)", "20%", "+5.98%", "€26,069M", "€2,737M", "10.5%", "2.00%", "€40.70", "€47.00", "-9.9%"],
    ["Base Case (Case 2)", "60%", "+10.28%", "€31,811M", "€3,881M", "12.2%", "2.50%", "€65.53", "€64.00", "+22.7%"],
    ["Bull Case (Case 3)", "20%", "+13.19%", "€36,237M", "€4,856M", "13.4%", "3.00%", "€91.27", "€81.00", "+55.2%"],
    ["Prob.-Weighted Expected Value", "100%", "+10.00%", "—", "—", "12.1%", "—", "—", "€64.00", "+22.7%"],
]
add_styled_table(
    ["Scenario", "Prob.", "5Y CAGR", "FY30E Rev", "FY30E EBITA", "ROS", "Term. g", "DCF (€)", "Target (€)", "Return"],
    scen_rows,
    col_widths=[1.48, 0.44, 0.62, 0.72, 0.76, 0.50, 0.56, 0.64, 0.74, 0.80],
    right_align_from=1,
    bold_rows={1, 3},
    sub_rows={3},
    font_size=7.4,
    caption="Table 14: Bear / Base / Bull Scenario Valuation Summary (20% / 60% / 20% Weights) [ASSUMPTION]",
    source="Equity Research Scenarios Tab (Live CHOOSE Switches verified 0.00 BS Check across Cases 1, 2, and 3).",
)


# ===========================================================================
# SECTION 7: CATALYSTS, KILL CRITERIA & RISK ASSESSMENT
# ===========================================================================
add_h1("7. Catalyst Calendar, Thesis Kill Criteria & Risk Assessment", page_break=True)

cat_rows = [
    ["Feb 2027", "FY2026 Preliminary Results & FY2027 Guidance", "Confirms first double-digit ROS (~10.0%), €29.5B+ orders & post-Raft Net Debt ≤€2.6B."],
    ["Mar 2027", "FY2026 Integrated Report & Dividend Proposal", "Progressive dividend hike (~€0.66–€0.70/sh) & updated 2027–2031 Industrial Plan targets."],
    ["H1 2027", "EU Commission Project Bromo Antitrust Ruling", "Clears Airbus (35%)/Leonardo (32.5%)/Thales (32.5%) Space JV; unlocks mid-triple-digit €M synergies."],
    ["H1 2027", "Aerostructures Strategic JV Partner Decision", "Potential equity/industrial partnership alongside Boeing 787 rate ramp toward FY2028E breakeven."],
    ["Q2–Q3 2027", "LRMV & LBA Systems First Serial Awards", "Italian Army AICS/MBT heavy-armor orders via Rheinmetall JV & NATO UAV contracts via Baykar JV."],
]
add_styled_table(
    ["Window", "Upcoming Catalyst Event", "Thesis Pillar & Expected Share Price Impact"],
    cat_rows,
    col_widths=[0.95, 2.35, 3.96],
    right_align_from=99,
    font_size=7.9,
    caption="Table 15: 12-Month Catalyst Calendar (December 2026 – Q4 2027)",
    source="Leonardo Investor Relations Calendar; European Commission Merger Registry; Equity Research Estimates.",
)

add_h2("Principal Investment Risks & Disconfirming Evidence")
risk_rows = [
    ["State Governance & Golden Power", "High / Med-High", "MEF (30.204%) replaced CEO Cingolani in May 2026 despite record performance; permanently caps takeover multiples."],
    ["Simultaneous M&A Integration", "Med-High / Med", "Absorbing IDV (€1.6B, -€90M Q2–Q3 FOCF seasonality) + Raft ($450M) simultaneously creates execution/WC risk."],
    ["Aerostructures / Boeing 787 Risk", "Medium / Med", "Six straight years of losses; renewed FAA/Boeing 787 pauses could defer FY2028E breakeven (~€100–150M/yr drag)."],
    ["Italian BTP Yields & WACC Risk", "High / Medium", "Italy 10Y BTP ~4.30% (135% debt/GDP); +100 bps WACC trims DCF fair value by €11.28/sh to €54.25 (TV = 82.8% EV)."],
    ["EU Sovereign Fiscal Fatigue", "High / Medium", "Fiscal tightening in Italy/France/Spain post-2027 could slow NATO 3.5% core spending & compress BtB <1.0x."],
    ["Project Bromo Antitrust Delay", "Medium / Med", "EU Commission remedies or blockage would forfeit Space synergies and leave TAS exposed to Starlink competition."],
    ["Ukraine Ceasefire De-Rating", "High Sent. / Med", "Diplomatic freeze headlines routinely spark 10%–20% EU defense multiple pullbacks despite 10Y physical restocking."],
    ["Fixed-Price / Supply-Chain Costs", "Medium / Med", "~55%–60% fixed-price EU contracts create 50–100 bps ROS risk from skilled labor, titanium, or energetics bottlenecks."],
    ["Tax NOL Exhaustion & FX", "Med / High (Modeled)", "Italian NOL exhaustion lifts cash tax to 26.5%–27.0% from FY26E; 10% EUR/USD rise trims translated EBITA ~3%–4%."],
]
add_styled_table(
    ["Risk Category", "Impact / Prob.", "Quantified Downside Mechanism & Mitigation"],
    risk_rows,
    col_widths=[1.70, 1.05, 4.51],
    right_align_from=99,
    font_size=7.7,
    caption="Table 16: Comprehensive Risk Matrix & Quantitative Sensitivity",
    source="Leonardo 2025 Integrated Annual Report (Risk Governance); Equity Research Stress Testing.",
)

add_h2("Explicit Thesis Kill Criteria (Downgrade / Review Triggers)")
add_bullet("Commercial Deceleration: ", "Trailing 12-month Group Book-to-Bill falls below 1.00x for two consecutive quarters or FY2027 orders drop below €24.0B.")
add_bullet("Margin Stagnation: ", "Consolidated EBITA ROS fails to cross 10.0% in FY2026E or Aerostructures annual EBITA loss widens above €120M.")
add_bullet("Balance Sheet Overreach: ", "Group Net Debt / EBITDA exceeds 1.8x via dilutive M&A or FY2026E Management FOCF falls below €1.10B.")
add_bullet("Alliance Breakdown: ", "EU Commission blocks Project Bromo outright without viable remedies or LRMV loses core Italian Army funding tranches.")


# ===========================================================================
# APPENDICES: DATA SOURCES & IMPORTANT DISCLOSURES
# ===========================================================================
add_h1("Appendix A: Data Sources & Primary Filing References", page_break=True)

sources_list = [
    ("Leonardo S.p.A. — 9M 2026 Results Press Release & Investor Presentation (Nov 5, 2026): ", "https://www.leonardo.com/en/investors/results-and-reports (audited/reviewed IFRS 9M 2026 KPIs, IDV consolidation, twice-raised FY2026 guidance, liquidity profile)."),
    ("Leonardo S.p.A. — Half-Year Financial Report as at 30 June 2026 (Jul 31, 2026): ", "https://www.leonardo.com/en/investors/results-and-reports (IDV purchase price allocation, H1 2026 balance sheet and segment notes)."),
    ("Leonardo S.p.A. — 2025 Integrated Annual Report (Audited EU-IFRS, Mar 2026): ", "https://www.leonardo.com/en/investors/results-and-reports (EY-audited FY2024–FY2025 IS/BS/CF, Notes 8, 12, 20, 21, 27–35, 40; exact Hensoldt 26.355M & Avio 9.030M share counts; 2025–2034 €9.3T TAM analysis pp. 32–41)."),
    ("Leonardo S.p.A. — 2026–2030 Industrial Plan Update (Mar 12, 2026): ", "https://www.leonardo.com/en/investors (multi-year operational efficiency, R&D, Michelangelo Security Dome & alliance roadmap)."),
    ("Leonardo S.p.A. — 2024 & 2022 Integrated Annual Reports: ", "https://www.leonardo.com/en/investors/results-and-reports (audited EU-IFRS FY2021–FY2024 historical financial statements)."),
    ("Leonardo S.p.A. — 16-Broker Analyst Consensus (Oct 9, 2026): ", "https://www.leonardo.com/en/investors/stock-info/analysts-consensus (Q3 2026 and FY2026–FY2030 consensus benchmarks including IDV)."),
    ("Leonardo DRS, Inc. (NASDAQ: DRS) — Raft LLC Acquisition Closing Release (Nov 30, 2026): ", "https://www.leonardodrs.com/news/ ($450M all-cash closing terms, ~$50M PV tax benefit, Year 1 adj. EPS accretion)."),
    ("Live Market, FX & Peer Valuation Data (yfinance, retrieved Nov 30, 2026): ", "Closing prices as of 2026-11-27/30 for LDO.MI (€52.18), RHM.DE, BA.L, HO.PA, SAF.PA, SAAB-B.ST, HAG.DE (€83.22), AM.PA, AIR.PA, LMT, RTX, NOC, GD, DRS ($34.16), AVIO.MI (€39.13), ^STOXX50E, FTSEMIB.MI; FX EUR/USD 1.0897, EUR/GBP 0.8346, EUR/SEK 11.2050."),
    ("NATO Hague Summit Communiqué (Jun 25, 2025) & European Commission / EDA Defense Data (2025–2026): ", "https://www.nato.int and https://eda.europa.eu (5.0% GDP 2035 target, €800B ReArm Europe, €150B SAFE facility allocations)."),
]
for lead, body in sources_list:
    add_bullet(lead, body, size=8.6)

add_h1("Appendix B: Important Disclosures & Analyst Review Disclaimer")
add_para(
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This initiating coverage draft was prepared solely for internal institutional research review by [ANALYST NAME — REVIEW REQUIRED]. It does NOT constitute personalized investment advice, an offer to buy or sell any security, or a published external research report. All forward financial projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and target valuation multiples are explicitly labeled [ASSUMPTION] and reconciled 100% to the companion Excel workbook (research/companies/LDOF.MI/models/LDOF.MI_Financial_Model_2026-11-30.xlsx). Historical figures are sourced strictly from Leonardo S.p.A.'s audited EU-IFRS Integrated Annual Reports, reviewed interim releases, and live market feeds as of November 27–30, 2026. Standardized Rating Definitions: BUY (Implied 12-month price return >= +15%), HOLD (-10% to +15%), SELL (<= -10%). GAAP/IFRS vs. Non-GAAP Reconciliation: Consolidated EBITA and Management FOCF are management KPIs reconciled explicitly to IFRS EBIT and Standard FCF in Tables 5–6; IFRS 2 Share-Based Compensation is strictly expensed inside IFRS EBIT and DCF UFCF. No analyst or contributor holds a personal financial interest disclosed herein pending formal compliance sign-off.",
    size=8.4,
    italic=True,
)

OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
doc.save(str(OUT_DOCX))
print(f"Successfully built {OUT_DOCX} with {FIG_COUNTER} embedded charts!")
