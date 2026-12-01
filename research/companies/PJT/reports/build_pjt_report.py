#!/usr/bin/env python3
"""
Assemble institutional Initiating Coverage DOCX report for PJT Partners Inc. (NYSE: PJT).
Reads ALL financial & valuation tables directly from the LibreOffice-recalculated Excel workbook
(PJT_Financial_Model_2026-11-30.xlsx, data_only=True) and embeds all 22 300 DPI PNG charts.
Zero raw markdown tokens guaranteed.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

PJT_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/PJT")
MODEL_XLSX = PJT_DIR / "models" / "PJT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = PJT_DIR / "reports" / "PJT_Research_Document_2026-11-30.md"
CHART_DIR = PJT_DIR / "reports" / "charts"
OUT_DOCX = PJT_DIR / "reports" / "PJT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
LIGHT_HEX = "F2F5F9"
WARN_HEX = "FFF3CD"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
SLATE_RGB = RGBColor(0x4A, 0x55, 0x68)
DARK_RGB = RGBColor(0x1A, 0x20, 0x2C)
RED_RGB = RGBColor(0x9B, 0x1C, 0x1C)
TEAL_RGB = RGBColor(0x1B, 0x8A, 0x6B)


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E0"):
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


def add_rich_runs(p, text, base_size=9.5, base_color=DARK_RGB, base_bold=False):
    """Parse **bold** and *italic* cleanly and strip backticks so ZERO raw markdown tokens appear."""
    clean = text.replace("`", "")
    # Tokenize **...** and *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.bold = base_bold
        else:
            r = p.add_run(tok.replace("**", "").replace("##", ""))
            r.bold = base_bold
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_body(doc, text, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text, square=False, size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    sym = "■  " if square else "•  "
    r0 = p.add_run(sym)
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.color.rgb = NAVY_RGB
    r0.bold = True
    add_rich_runs(p, text, base_size=size)
    return p


def add_h1(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4.5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title.replace("`", "").replace("**", "").upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12.2)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7.5)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.6)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5.5)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", "").replace("**", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(9.8)
    r.font.bold = True
    r.font.color.rgb = TEAL_RGB
    return p


def add_chart(doc, fname, caption, width_in=5.85):
    path = CHART_DIR / fname
    if not path.exists():
        raise FileNotFoundError(f"Missing chart: {path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width_in))

    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.space_before = Pt(0)
    pc.paragraph_format.space_after = Pt(4.5)
    rc = pc.add_run(caption.replace("`", "").replace("**", ""))
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.0)
    rc.font.italic = True
    rc.font.color.rgb = SLATE_RGB


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, total_rows=None, font_size=8.2, footnote=None, pad_v=36):
    bold_rows = set(bold_rows or [])
    total_rows = set(total_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    tr_hdr = tbl.rows[0]
    trPr = tr_hdr._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for ci, h in enumerate(headers):
        cell = tr_hdr.cells[ci]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v + 8, bottom=pad_v + 8, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for ri, rdata in enumerate(rows):
        tr = tbl.rows[ri + 1]
        tr._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_tot = ri in total_rows
        is_bld = ri in bold_rows or is_tot
        bg = TOTAL_HEX if is_tot else (LIGHT_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(rdata):
            cell = tr.cells[ci]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("**", "").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = NAVY_RGB if is_tot else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(1.5)
        pf.paragraph_format.space_after = Pt(4.5)
        rf = pf.add_run(footnote.replace("`", "").replace("**", ""))
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.4)
        rf.font.italic = True
        rf.font.color.rgb = SLATE_RGB
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(0)
        p_sp.paragraph_format.space_after = Pt(3)
    return tbl


def extract_md_section(md_text, header_prefix):
    """Extract clean paragraphs/subheaders/bullets from a named section in Task 1 Research Document."""
    lines = md_text.splitlines()
    start = None
    for i, ln in enumerate(lines):
        if ln.strip().startswith(header_prefix):
            start = i + 1
            break
    if start is None:
        return []
    out = []
    for ln in lines[start:]:
        if ln.strip().startswith("## ") and not ln.strip().startswith(header_prefix):
            break
        out.append(ln)
    return out


def render_md_lines(doc, lines, skip_tables=False):
    """Render Task 1 markdown lines cleanly into DOCX with zero raw markdown artifacts."""
    in_table = False
    for raw in lines:
        ln = raw.strip()
        if not ln or ln == "---":
            in_table = False
            continue
        if ln.startswith("|"):
            in_table = True
            if skip_tables:
                continue
            continue
        if in_table and ln.startswith("*Sources:"):
            in_table = False
            continue
        if ln.startswith("### "):
            add_h2(doc, ln[4:].strip())
        elif ln.startswith("#### "):
            add_h3(doc, ln[5:].strip())
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), square=False)
        elif ln.startswith("- "):
            add_bullet(doc, ln[2:].strip(), square=False)
        else:
            add_body(doc, ln)


def fmt_curr(v):
    if v is None:
        return "—"
    return f"(${abs(v):,.1f})" if v < 0 else f"${v:,.1f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return "—"
    return f"{v*100:.1f}%"


def fmt_px(v):
    if v is None or isinstance(v, str):
        return "—"
    return f"${v:,.2f}"


def main():
    # Load audited recalculated Excel workbook (data_only=True)
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    md_text = RESEARCH_MD.read_text()

    doc = Document()
    # Margins: 0.70" top/bottom, 0.70" left/right -> 7.1" content width (dense institutional layout)
    for sec in doc.sections:
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True
        # Running header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("PJT Partners Inc. (NYSE: PJT)  |  Initiating Coverage  |  HOLD ($158.00 Target)  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = SLATE_RGB
        # Running footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  November 30, 2026  |  [ANALYST NAME — REVIEW REQUIRED]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.color.rgb = SLATE_RGB

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER SHEET
    # ==========================================================================
    # Prominent Draft Notice Bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.cell(0, 0)
    set_cell_shading(dc, WARN_HEX)
    set_cell_margins(dc, top=40, bottom=40, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for: [ANALYST NAME — REVIEW REQUIRED]")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = RED_RGB

    # Navy Masthead Banner
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mast.cell(0, 0), mast.cell(0, 1)
    set_cell_shading(mc0, NAVY_HEX)
    set_cell_shading(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=90, bottom=90, left=110, right=60)
    set_cell_margins(mc1, top=90, bottom=90, left=60, right=110)
    mc0.width, mc1.width = Inches(4.7), Inches(2.4)

    p0 = mc0.paragraphs[0]
    r = p0.add_run("INITIATING COVERAGE\n")
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p0.add_run("PJT Partners Inc. (NYSE: PJT)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(17); r2.font.bold = True; r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r3 = p0.add_run("Premier Advisory Compounder Priced for Quality — Wait for Better Entry")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.font.italic = True; r3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rr = p1.add_run(f"RATING: {ws_val['C19'].value.upper()}\n")
    rr.font.name = "Calibri"; rr.font.size = Pt(14); rr.font.bold = True; rr.font.color.rgb = RGBColor(0xFF, 0xE0, 0x82)
    rr2 = p1.add_run(f"12M Target: ${ws_val['C15'].value:.2f}\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(12); rr2.font.bold = True; rr2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rr3 = p1.add_run(f"Spot (2026-11-27): ${ws_dcf['C9'].value:.2f} ({ws_val['C16'].value*100:+.1f}%)\nDate: November 30, 2026")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = RGBColor(0xE6, 0xEE, 0xF8)

    # Compact Market & Valuation Snapshot Strip
    snap_hdrs = ["Spot Price", "12M Target", "Implied Return", "52W Range", "Econ. Mkt Cap", "Enterprise Value", "FY27E P/E", "Div. Yield"]
    snap_vals = [[
        f"${ws_dcf['C9'].value:.2f}",
        f"${ws_val['C15'].value:.2f}",
        f"{ws_val['C16'].value*100:+.1f}% ({ws_val['C18'].value*100:+.1f}% TR)",
        "$127.73 – $195.62",
        f"${ws_dcf['C11'].value:,.1f}M",
        f"${ws_dcf['C16'].value:,.1f}M",
        f"{ws_cmp['N22'].value:.1f}x",
        f"{ws_val['C17'].value*100:.2f}%",
    ]]
    add_styled_table(doc, snap_hdrs, snap_vals, font_size=7.9, bold_rows=[0])

    # 4 Quantified Square Executive Bullets
    add_bullet(doc, "**Initiate at HOLD with $158.00 Target (+6.5% Price / +7.2% Total Return):** PJT Partners is an elite, debt-free independent advisory franchise combining Strategic Advisory, #1 global Restructuring & Special Situations, and fast-growing PJT Park Hill secondaries. Despite a -24.1% pullback from its $195.62 high after a lumpy Q3 2026 (-13.9% YoY rev), shares at $148.39 (17.4x FY27E Adj. If-Converted EPS of $8.53; 12.4x EV/FY27E EBIT) fairly price quality vs. peers (HLI 15.8x, EVR 13.7x, median 12.9x).", square=True, size=8.4)
    add_bullet(doc, "**Counter-Cyclical Earnings Engine & Elite Partner Productivity:** Revenue grew +14.8% to $1,713.7M in FY2025A and reached a record $1,824.8M LTM 3Q26A (9M26 +9.4% YoY) across 133 partners ($12.9M rev/partner) and 16 global offices. PJT's #1 Restructuring franchise anchors a 0.89 empirical 5Y beta (vs. 1.44 peer median), while maturing partner cohorts improved the GAAP comp ratio from 69.8% (FY23A) to 66.9% LTM 3Q26A.", square=True, size=8.4)
    add_bullet(doc, "**Strict SBC & Up-C Valuation Discipline:** We value PJT on a Total Economic basis using 42.698M Q3 2026 If-Converted diluted shares ($6,336.0M market cap; $0.0M economic NCI; $766.5M cash & U.S. Treasuries; $0 debt) and strictly expense 100% of SBC ($241.1M LTM, 13.2% of rev) in Operating Income and DCF UFCF. Our blended target weights 60% Perpetuity DCF ($161.97 at WACC 9.94%, g 3.00%), 20% NTM P/E ($144.95 at 17.0x), and 20% EV/NTM EBIT ($160.23 at 13.5x).", square=True, size=8.4)
    add_bullet(doc, "**Key Catalysts & Entry Discipline:** Bear/Base/Bull targets span $107.00 (-27.9%) / $158.00 (+6.5%) / $201.00 (+35.5%), with probability-weighted value of $156.00 (+5.1%). We would upgrade to Buy below ~$137/sh (>=15% upside) or if Q4 2026 / H1 2027 M&A and continuation-vehicle closings re-accelerate growth above 12% while driving GAAP comp ratio below 65.5%.", square=True, size=8.4)

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_vs_benchmarks.png",
              "Figure 1: PJT Partners 5-Year Stock Price vs. $158.00 Target & Indexed Return vs. S&P 500 and XLF (as of 2026-11-27).",
              width_in=3.65)

    # Page 1 Compact Financial Summary Table (FY23A–FY30E directly from audited workbook!)
    cols_p1 = [4, 5, 6, 7, 8, 9, 10, 12]  # D=FY23A, E=FY24A, F=FY25A, G=LTM3Q26, H=FY26E, I=FY27E, J=FY28E, L=FY30E
    p1_hdrs = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(4, c).value for c in cols_p1]
    p1_rows = [
        ["Total Revenues"] + [fmt_curr(ws_is.cell(5, c).value) for c in cols_p1],
        ["  YoY Growth %"] + [fmt_pct(ws_is.cell(6, c).value) for c in cols_p1],
        ["GAAP Comp Ratio (%)"] + [fmt_pct(ws_is.cell(11, c).value) for c in cols_p1],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_curr(ws_is.cell(21, c).value) for c in cols_p1],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(22, c).value) for c in cols_p1],
        ["Adjusted If-Converted EPS ($)"] + [fmt_px(ws_is.cell(46, c).value) for c in cols_p1],
        ["Economic FCF (Ex-SBC)"] + [fmt_curr(ws_cf.cell(39, c).value) for c in cols_p1],
        ["Cash & U.S. Treasuries ($M)"] + [fmt_curr(ws_bs.cell(8, c).value) for c in cols_p1],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 3, 5], total_rows=[5], font_size=7.3, pad_v=18,
                     footnote="Source: PJT Form 10-Ks / Q3 2026 Form 10-Q; FY26E–FY30E Base Case Model (PJT_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    doc.add_page_break()

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY DEBATES
    # ==========================================================================
    add_h1(doc, "1. Investment Thesis & Key Market Debates")
    add_body(doc, "We initiate coverage on **PJT Partners Inc. (NYSE: PJT)** with a **Hold** rating and a **12-month target price of $158.00**, implying **+6.5% capital appreciation** (+7.2% total return including the $1.00 annualized regular dividend) from the November 27, 2026 closing price of $148.39. Over the decade since its October 1, 2015 spin-off from Blackstone Inc., PJT has compounded revenue more than 350% to $1,713.7M in FY2025A and a record $1,824.8M on an LTM 3Q26A basis, establishing itself alongside Evercore and Houlihan Lokey at the apex of independent global advisory franchises.")
    add_body(doc, "Our **Hold** stance reflects valuation discipline rather than any structural concern over franchise quality. Following a steep -24.1% drawdown from its $195.62 52-week high after a lumpy Q3 2026 revenue miss ($385.1M, -13.9% YoY), PJT now trades at **17.4x** our normalized FY2027E Adjusted If-Converted EPS ($8.53, assuming a conservative 22.0% normalized corporate tax rate), **2.69x** EV/FY2027E Revenue, and **12.4x** EV/FY2027E EBIT. While PJT's counter-cyclical Restructuring moat, fast-scaling Park Hill secondaries platform, zero-debt $766.5M cash fortress, and 9.3% 5-year projected revenue CAGR warrant a clear premium to boutique peers (7-peer median 12.9x NTM P/E; Houlihan Lokey 15.8x; Evercore 13.7x), current pricing already captures much of our Base Case intrinsic value ($161.97 Perpetuity DCF; $158.22 unrounded blended target).")

    add_h2(doc, "The Core Institutional Debate: Bull vs. Bear Perspectives")
    add_bullet(doc, "**Bull Case ($201.00, +35.5%):** Global M&A mega-deals ($1.3T in H1 2026, >2x YoY) and PE buyouts ($601.9B, strongest H1 since 1980) convert into multi-year Strategic Advisory fee realizations across PJT's expanded 133-partner bench; global PE secondaries surpass $300B+, propelling PJT Park Hill to new highs; operating leverage pushes GAAP compensation ratio down to 61.8% and EBIT margin to 27.4% by FY2030E.")
    add_bullet(doc, "**Bear Case ($107.00, -27.9%):** Sticky ~5% long-term yields (`^TNX` 4.94%) and antitrust friction stall M&A closings; crowding across 125+ active GP-led continuation vehicles slows Park Hill monetization; aggressive lateral retention holds GAAP comp ratio elevated at 68%+, compressing EBIT margins back toward 18%–19% and derating PJT's P/E multiple toward the 13x boutique peer median.")
    add_bullet(doc, "**Base Case ($158.00, +6.5% — Hold):** Balanced 9.3% 5-year revenue CAGR ($1,714M FY25A → $2,675M FY30E) with measured comp-ratio leverage (67.6% → 64.0%) and EBIT margin expansion (+420 bps to 24.2%). Strict SBC expensing ($1.50B cumulative FY26E–FY30E) anchors Perpetuity DCF at $161.97/sh, converging with NTM P/E ($144.95) and EV/NTM EBIT ($160.23) at $158.00.")

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW & UP-C PARTNERSHIP STRUCTURE
    # ==========================================================================
    add_h1(doc, "2. Company Overview & Up-C Partnership Architecture")
    render_md_lines(doc, extract_md_section(md_text, "## 1. Company Overview"), skip_tables=True)
    add_chart(doc, "chart_02_revenue_and_growth_trajectory.png", "Figure 2: PJT Partners Annual Revenue Trajectory ($M) & YoY Growth (FY2021A–FY2030E Base Case).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue Mix by Fee Stream — Advisory, Placement & Interest/Other (FY2021A–FY2030E).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Geographic Revenue Diversification — U.S., U.K. & Other International (FY2022A–FY2030E).")
    add_chart(doc, "chart_05_quarterly_revenue_and_pretax.png", "Figure 5: Quarterly Revenue Lumpiness vs. GAAP Pre-Tax Margin Stability (Q1 2025A – Q3 2026A).")
    add_chart(doc, "chart_14_upc_ownership_and_share_bridge.png", "Figure 6: Up-C Economic Ownership Split (64.6% Public / 35.4% Partnership Units) & Diluted Share Bridge (Q3 2026).")

    # ==========================================================================
    # SECTION 3: COMPANY HISTORY
    # ==========================================================================
    add_h1(doc, "3. Company History & Strategic Evolution")
    render_md_lines(doc, extract_md_section(md_text, "## 2. Company History"), skip_tables=True)

    # ==========================================================================
    # SECTION 4: MANAGEMENT TEAM & CORPORATE GOVERNANCE
    # ==========================================================================
    add_h1(doc, "4. Management Team, CFO Succession & Corporate Governance")
    render_md_lines(doc, extract_md_section(md_text, "## 3. Management Team & Corporate Governance"), skip_tables=True)

    # ==========================================================================
    # SECTION 5: PRODUCTS & SERVICES
    # ==========================================================================
    add_h1(doc, "5. Products & Services — Three-Pillar Advisory Ecosystem")
    render_md_lines(doc, extract_md_section(md_text, "## 4. Products & Services"), skip_tables=True)

    # ==========================================================================
    # SECTION 6: CUSTOMERS, GO-TO-MARKET & PARTNER ECONOMICS
    # ==========================================================================
    add_h1(doc, "6. Customers, Go-to-Market & Partner Economics")
    render_md_lines(doc, extract_md_section(md_text, "## 5. Customers & Go-to-Market"), skip_tables=True)
    add_chart(doc, "chart_06_partner_scale_and_productivity.png", "Figure 7: Franchise Scaling — Global Partner Count & Revenue per Partner Productivity (FY2021A–FY2030E).")

    # ==========================================================================
    # SECTION 7: INDUSTRY OVERVIEW
    # ==========================================================================
    add_h1(doc, "7. Industry Overview & 2025–2026 Capital Markets Cycle")
    render_md_lines(doc, extract_md_section(md_text, "## 6. Industry Overview"), skip_tables=True)
    add_chart(doc, "chart_15_global_ma_and_secondaries_tam.png", "Figure 8: Global Private Equity Secondaries Volume Surge ($233B–$250B) & PJT Global Advisory Fee TAM [ASSUMPTION].")

    # ==========================================================================
    # SECTION 8: COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY
    # ==========================================================================
    add_h1(doc, "8. Competitive Landscape & Market Opportunity (TAM)")
    render_md_lines(doc, extract_md_section(md_text, "## 7. Competitive Landscape"), skip_tables=True)
    add_chart(doc, "chart_16_peer_ntm_pe_comparison.png", "Figure 9: Boutique Advisory Peer Group — NTM P/E Multiple Benchmarking (as of 2026-11-27).")
    add_chart(doc, "chart_17_peer_ev_ebit_and_margin.png", "Figure 10: Operating Margin vs. EV / NTM Revenue Valuation Scatter Across Independent Advisory Peers.")
    add_chart(doc, "chart_18_peer_beta_countercyclical.png", "Figure 11: Counter-Cyclical Stability — 5-Year Monthly Equity Beta (PJT & HLI vs. Pure M&A Boutiques).")
    render_md_lines(doc, extract_md_section(md_text, "## 8. Market Opportunity (TAM)"), skip_tables=True)

    # ==========================================================================
    # SECTION 9: FINANCIAL MODEL ANALYSIS & PROJECTION ASSUMPTIONS
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "9. Integrated Financial Model Analysis & Projection Assumptions")
    add_body(doc, "Our 9-tab integrated financial model (`PJT_Financial_Model_2026-11-30.xlsx`, 1,405 live formulas, zero errors, Balance Sheet check = $0.00 across Bear/Base/Bull) anchors on audited FY2021A–FY2025A SEC Form 10-K filings and unaudited Q3 2026 Form 10-Q results (LTM 3Q26A revenue $1,824.8M), projecting five full fiscal years through FY2030E.")

    add_h2(doc, "Key Projection Drivers & Strict SBC Discipline [ASSUMPTION]")
    add_bullet(doc, "**Revenue Compounding (+9.3% FY25–FY30E CAGR):** We project FY2026E revenue of $1,859.3M (+8.5% YoY, implying Q4 2026E of $569.7M / +6.5% YoY vs. Q4 2025A $535.2M; closely aligned with Street consensus $1,850.6M), accelerating to +11.5% in FY2027E ($2,073.8M) as H1 2026 mega-deal announcements close and Park Hill Private Capital Solutions clears continuation-vehicle congestion, before moderating smoothly to +10.2% (FY28E), +8.7% (FY29E), and +7.7% (FY30E, $2,675.4M).")
    add_bullet(doc, "**Measured Compensation Ratio Compression (-360 bps FY25–FY30E):** As PJT's 2023–2025 lateral partner cohorts mature (partner count scaling from 133 at YE25 to ~178 by FY30E), we model GAAP Compensation & Benefits stepping down from 67.6% in FY2025A (66.9% LTM) to 66.8% (FY26E), 65.8% (FY27E), 65.0% (FY28E), 64.5% (FY29E), and 64.0% (FY30E). **Crucially, Stock-Based Compensation ($252.9M FY26E rising to $342.5M FY30E, ~12.8%–13.6% of revenue) remains 100% expensed inside GAAP Operating Income and DCF UFCF.**")
    add_bullet(doc, "**Fixed-Cost Non-Comp Leverage & Normalized Economic Tax Rate:** Non-compensation expenses step down from 12.8% of revenue in FY2026E (reflecting NYC/London/Riyadh/Stockholm office build-outs and AI/tech spend) to 11.8% by FY2030E, lifting GAAP Operating (Pre-Tax) Margin by +420 bps from 20.0% (FY25A) to **24.2% ($647.5M)** by FY2030E. Rather than extrapolating FY2025's 14.1% RSU tax-windfall rate, we model a conservative **22.0% normalized If-Converted corporate tax rate** across FY2026E–FY2030E.")
    add_bullet(doc, "**Asset-Light Cash Conversion & Share Count Reduction:** CapEx normalizes from $45.9M (2.7% of rev in FY25A office build-out) to $35.3M (1.9%) in FY26E and 1.2% of revenue thereafter. Economic FCF ex-SBC expands from $246.1M (FY25A) to **$516.4M (FY30E)**, funding ~$411M–$456M annually in Class A repurchases, cash-settled Partnership Unit exchanges, employee tax withholdings, and dividends — shrinking If-Converted diluted shares from 43.875M (FY25A) to 42.698M (Q3 2026) and **40.650M by FY2030E** while building Cash & U.S. Treasuries to $1,689.3M with zero debt.")

    # Full Income Statement Table (FY22A–FY30E, 9 cols)
    add_h2(doc, "Consolidated Income Statement Summary (FY2022A–FY2030E, $M)")
    is_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY22A..FY30E (incl LTM) -> let's use 9 crisp annual + LTM cols: FY22, FY23, FY24, FY25, LTM, 26E, 27E, 28E, 30E
    is_c = [3, 4, 5, 6, 7, 8, 9, 10, 12]
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value for c in is_c]
    is_tbl_rows = [
        ["Total Revenues"] + [fmt_curr(ws_is.cell(5, c).value) for c in is_c],
        ["  YoY Growth %"] + [fmt_pct(ws_is.cell(6, c).value) for c in is_c],
        ["Cash & Other Compensation"] + [fmt_curr(ws_is.cell(8, c).value) for c in is_c],
        ["Stock-Based Comp (Strictly Expensed)"] + [fmt_curr(ws_is.cell(9, c).value) for c in is_c],
        ["Total Compensation & Benefits"] + [fmt_curr(ws_is.cell(10, c).value) for c in is_c],
        ["  GAAP Comp Ratio (%)"] + [fmt_pct(ws_is.cell(11, c).value) for c in is_c],
        ["Total Non-Compensation Expenses"] + [fmt_curr(ws_is.cell(18, c).value) for c in is_c],
        ["  Non-Comp Ratio (%)"] + [fmt_pct(ws_is.cell(19, c).value) for c in is_c],
        ["GAAP Operating / Pre-Tax Income (EBIT)"] + [fmt_curr(ws_is.cell(21, c).value) for c in is_c],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(22, c).value) for c in is_c],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_curr(ws_is.cell(23, c).value) for c in is_c],
        ["Provision for Income Taxes (GAAP)"] + [fmt_curr(ws_is.cell(25, c).value) for c in is_c],
        ["Consolidated Net Income (GAAP)"] + [fmt_curr(ws_is.cell(27, c).value) for c in is_c],
        ["Less: Net Income to NCI (Units)"] + [fmt_curr(ws_is.cell(29, c).value) for c in is_c],
        ["Net Income to PJT Partners Inc."] + [fmt_curr(ws_is.cell(30, c).value) for c in is_c],
        ["Adjusted Pre-Tax Income (Non-GAAP)"] + [fmt_curr(ws_is.cell(39, c).value) for c in is_c],
        ["Adjusted Net Income, If-Converted"] + [fmt_curr(ws_is.cell(43, c).value) for c in is_c],
        ["If-Converted Diluted Shares (M)"] + [f"{ws_is.cell(45, c).value:.2f}" for c in is_c],
        ["Adjusted Diluted EPS, If-Converted ($)"] + [fmt_px(ws_is.cell(46, c).value) for c in is_c],
    ]
    add_styled_table(doc, is_hdrs, is_tbl_rows, bold_rows=[0, 4, 8, 12, 14, 16, 18], total_rows=[8, 18], font_size=7.3,
                     footnote="Source: PJT Form 10-Ks / Q3 2026 Form 10-Q; FY26E–FY30E Base Case Model (PJT_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].")

    add_chart(doc, "chart_07_compensation_ratio_and_sbc.png", "Figure 12: GAAP Compensation Ratio Breakdown — Cash Compensation vs. SBC % of Revenue (FY2021A–FY2030E).")
    add_chart(doc, "chart_08_non_compensation_expense_mix.png", "Figure 13: Non-Compensation Expense Trajectory & Fixed-Cost Leverage (FY2021A–FY2030E).")
    add_chart(doc, "chart_09_ebit_and_margin_expansion.png", "Figure 14: GAAP Operating / Pre-Tax Income ($M) & Operating Margin Expansion (FY2021A–FY2030E).")
    add_chart(doc, "chart_10_adjusted_eps_and_gaap_bridge.png", "Figure 15: Adjusted Diluted EPS (If-Converted) Trajectory with Normalized 22.0% Tax Rate (FY2021A–FY2030E).")

    # Cash Flow & Balance Sheet Tables
    add_h2(doc, "Cash Flow Statement & Balance Sheet Summary (FY2022A–FY2030E, $M)")
    cf_hdrs = ["Cash Flow & Capital Return ($M)"] + [ws_cf.cell(4, c).value for c in is_c]
    cf_tbl_rows = [
        ["Cash Flow from Operations (CFO)"] + [fmt_curr(ws_cf.cell(14, c).value) for c in is_c],
        ["Capital Expenditures (CapEx)"] + [fmt_curr(ws_cf.cell(17, c).value) for c in is_c],
        ["Cash Flow from Investing (CFI)"] + [fmt_curr(ws_cf.cell(20, c).value) for c in is_c],
        ["Cash Flow from Financing (CFF)"] + [fmt_curr(ws_cf.cell(29, c).value) for c in is_c],
        ["GAAP Free Cash Flow (CFO + CapEx)"] + [fmt_curr(ws_cf.cell(37, c).value) for c in is_c],
        ["Economic FCF (Ex-SBC = GAAP FCF - SBC)"] + [fmt_curr(ws_cf.cell(39, c).value) for c in is_c],
        ["Total Capital Returned (Buybacks/Exch/Div)"] + [fmt_curr(ws_cf.cell(41, c).value) for c in is_c],
        ["Cash Tie-Out Check (CF - BS Cash)"] + [f"{ws_cf.cell(42, c).value:.2f}" for c in is_c],
    ]
    add_styled_table(doc, cf_hdrs, cf_tbl_rows, bold_rows=[0, 4, 5, 7], total_rows=[5], font_size=7.3,
                     footnote="Source: Audited PJT Form 10-Ks / Q3 2026 Form 10-Q; FY26E–FY30E Base Case Model [ASSUMPTION].")

    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace(" (9/30/26)", "") for c in is_c]
    bs_tbl_rows = [
        ["Cash & Cash Equivalents"] + [fmt_curr(ws_bs.cell(6, c).value) for c in is_c],
        ["Short-Term U.S. Treasury Investments"] + [fmt_curr(ws_bs.cell(7, c).value) for c in is_c],
        ["Total Cash & U.S. Treasuries"] + [fmt_curr(ws_bs.cell(8, c).value) for c in is_c],
        ["Accounts Receivable, Net"] + [fmt_curr(ws_bs.cell(9, c).value) for c in is_c],
        ["Goodwill & Intangibles, Net"] + [fmt_curr((ws_bs.cell(10, c).value or 0) + (ws_bs.cell(11, c).value or 0)) for c in is_c],
        ["Total Assets"] + [fmt_curr(ws_bs.cell(16, c).value) for c in is_c],
        ["Accrued Compensation & Benefits"] + [fmt_curr(ws_bs.cell(19, c).value) for c in is_c],
        ["Operating Lease Liabilities (ASC 842)"] + [fmt_curr(ws_bs.cell(21, c).value) for c in is_c],
        ["TRA Contractual Obligation"] + [fmt_curr(ws_bs.cell(22, c).value) for c in is_c],
        ["Funded Debt ($100M Revolver Undrawn)"] + [fmt_curr(ws_bs.cell(25, c).value) for c in is_c],
        ["Total Liabilities"] + [fmt_curr(ws_bs.cell(26, c).value) for c in is_c],
        ["Total PJT Partners Inc. Equity"] + [fmt_curr(ws_bs.cell(33, c).value) for c in is_c],
        ["Non-Controlling Interests (Book)"] + [fmt_curr(ws_bs.cell(34, c).value) for c in is_c],
        ["Total Equity (Incl. NCI)"] + [fmt_curr(ws_bs.cell(35, c).value) for c in is_c],
        ["Balance Sheet Check (Assets - L&E)"] + [f"{ws_bs.cell(39, c).value:.2f}" for c in is_c],
    ]
    add_styled_table(doc, bs_hdrs, bs_tbl_rows, bold_rows=[2, 5, 10, 13, 14], total_rows=[5, 14], font_size=7.3,
                     footnote="Source: Audited PJT Form 10-Ks / Q3 2026 Form 10-Q (as of 2026-09-30); FY26E–FY30E Base Case Model [ASSUMPTION]. BS Check = 0.00 across all scenarios.")

    add_chart(doc, "chart_11_gaap_vs_economic_fcf.png", "Figure 16: Cash Flow Quality — GAAP Free Cash Flow vs. Economic Free Cash Flow Ex-SBC (FY2021A–FY2030E).")
    add_chart(doc, "chart_12_cash_and_treasuries_fortress.png", "Figure 17: Debt-Free Balance Sheet — Cash & Short-Term U.S. Treasury Growth (FY2021A–FY2030E).")
    add_chart(doc, "chart_13_capital_return_and_share_count.png", "Figure 18: Capital Return Program ($800M Authorization) & Total Economic Share Count Reduction (FY2021A–FY2030E).")

    # ==========================================================================
    # SECTION 10: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "10. Scenario Analysis (Bear / Base / Bull)")
    add_body(doc, "Our model embeds a single workbook-wide `Case` switch (`Scenarios!C4`) toggling every operating statement, cash flow, balance sheet roll-forward, and DCF output dynamically across Bear (Case 1), Base (Case 2), and Bull (Case 3) regimes with zero balance-sheet discrepancies in all three cases:")

    sc_hdrs = ["Scenario", "Prob.", "FY25–30E Rev CAGR", "FY30E Rev ($M)", "FY30E EBIT Margin", "Target ($/sh)", "Return vs. Spot", "Weighted Contrib."]
    sc_rows = []
    for r in range(32, 36):
        is_tot = (r == 35)
        sc_rows.append([
            ws_val.cell(r, 1).value,
            fmt_pct(ws_val.cell(r, 2).value),
            "—" if is_tot else fmt_pct(ws_val.cell(r, 3).value),
            "—" if is_tot else fmt_curr(ws_val.cell(r, 4).value),
            "—" if is_tot else fmt_pct(ws_val.cell(r, 5).value),
            fmt_px(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
            fmt_px(ws_val.cell(r, 8).value),
        ])
    add_styled_table(doc, sc_hdrs, sc_rows, bold_rows=[1, 3], total_rows=[3], font_size=8.0,
                     footnote="Source: PJT_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs). Probability-weighted expected value = $156.00 (+5.1%).")

    add_bullet(doc, "**Bear Case ($107.00, -27.9%, 25% Probability):** Global M&A stalls under ~5% long-term yields and heightened antitrust blocking; Park Hill continuation-vehicle congestion lingers; revenue compounds at just +3.7% CAGR to $2,051.3M by FY30E; GAAP comp ratio re-inflates to 67.8%–68.8%, holding EBIT margin at 19.2% and terminal g at 2.50% (Perpetuity DCF $104.30; NTM P/E $102.05; EV/EBIT $117.73).")
    add_bullet(doc, "**Base Case ($158.00, +6.5%, 50% Probability):** Disciplined partner additions (133 → 178) and steady Strategic Advisory, Restructuring, and Park Hill execution compound revenue at +9.3% CAGR to $2,675.4M by FY30E; GAAP comp ratio steps down to 64.0% and EBIT margin expands to 24.2% with terminal g of 3.00% (Perpetuity DCF $161.97; NTM P/E $144.95; EV/EBIT $160.23).")
    add_bullet(doc, "**Bull Case ($201.00, +35.5%, 25% Probability):** Sustained global mega-deal M&A super-cycle ($5T+ annual volume) and $300B+ PE secondaries expansion drive +13.3% revenue CAGR to $3,199.3M by FY30E; operating leverage compresses GAAP comp ratio to 61.8% (27.4% EBIT margin, terminal g 3.25%), lifting Perpetuity DCF to $215.56 and blended target to $201.00.")

    # ==========================================================================
    # SECTION 11: VALUATION ANALYSIS (WACC, DCF, COMPS, FOOTBALL FIELD)
    # ==========================================================================
    add_h1(doc, "11. Valuation Analysis & Blended 12-Month Target Price")
    add_body(doc, "Because PJT is an asset-light, pure-play advisory investment bank with zero funded debt, $766.5M of cash & short-term U.S. Treasuries, and an Up-C partnership structure, we avoid mechanical industrial EV/EBITDA shortcuts. Instead, we anchor valuation on an **Advisory Fee-Based Perpetuity DCF (60% weight)** with strict SBC expensing, cross-checked and blended with **Boutique Peer NTM P/E (20% weight)** and **Boutique Peer EV/NTM Operating Income (20% weight)**.")

    add_h2(doc, "WACC Build & DCF Valuation Bridge")
    add_body(doc, "Using gross-capitalization weights (**100.0% Equity / 0.0% Funded Debt / 0.0% Preferred**), spot 10-Year U.S. Treasury risk-free rate of **4.94%** (`^TNX` close 2026-11-27), a blended institutional equity beta of **1.00** (blending PJT's 0.89 5-year empirical beta with pure-play boutique peer median 1.44), and a **5.00%** U.S. ERP yields a **WACC of 9.94%**. Discounting explicit FY2026E–FY2030E Unlevered Free Cash Flows ($295.6M → $480.5M, strictly ex-SBC, taxed at 22.0% If-Converted) mid-year (`t - 0.5`) yields **$1,490.8M** in explicit PV. Adding Perpetuity Terminal Value at `g = 3.00%` (discounted consistently at mid-year `N - 0.5 = 4.5`, PV = **$4,658.6M**, implying a conservative **10.6x FY2030E EBITDA** exit multiple) produces Implied Enterprise Value of **$6,149.4M**. Note that Terminal Value represents **75.8% of EV** — a natural feature of a 9%+ compounding asset-light advisory franchise rather than a flaw; we explicitly disclose this diagnostic without tuning WACC or `g`. Adding **$766.5M** in Cash & U.S. Treasuries and deducting $0.0M Gross Debt and $0.0M Economic NCI yields **$6,915.9M** in Implied Equity Value, or **$161.97/sh** across **42.698M** If-Converted diluted shares (cross-checked by Exit Multiple DCF at 13.0x FY30E EBITDA end-of-year `N = 5.0` = **$180.11/sh**; stress-tested on 44.865M gross fully-diluted shares = $154.14/sh and deducting $36.4M gross TRA without DTA credit = $161.12/sh).")

    add_chart(doc, "chart_19_dcf_ufcf_and_pv_waterfall.png", "Figure 19: DCF Explicit 5-Year UFCF (Strictly Ex-SBC) & Enterprise-to-Equity Value Bridge ($M).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20: Live 5x5 DCF Sensitivity Heatmap — Implied Share Price ($) Across WACC vs. Terminal Growth (g).")
    add_chart(doc, "chart_29_dcf_exit_multiple_heatmap.png", "Figure 21: Live 5x5 Cross-Check Sensitivity Heatmap — Implied Share Price ($) Across WACC vs. Exit EBITDA Multiple.")

    # Boutique Peer Comps Table (pulled directly from Comparable Companies tab!)
    add_h2(doc, "Boutique Advisory Comparable Company Benchmarking")
    cmp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV ($M)", "NTM Rev", "Op. Mgn", "EV/NTM Rev", "EV/EBIT", "NTM P/E"]
    cmp_rows_out = []
    for r in list(range(7, 14)) + [18, 22]:
        nm = ws_cmp.cell(r, 1).value
        if r == 18:
            nm = "Peer Median (7 EV-Comparable Peers)"
        elif r == 22:
            nm = "PJT Partners (PJT — Base Model)"
        cmp_rows_out.append([
            nm,
            "—" if r == 18 else fmt_px(ws_cmp.cell(r, 2).value),
            "—" if r == 18 else fmt_curr(ws_cmp.cell(r, 3).value),
            "—" if r == 18 else fmt_curr(ws_cmp.cell(r, 6).value),
            "—" if r == 18 else fmt_curr(ws_cmp.cell(r, 8).value),
            fmt_pct(ws_cmp.cell(r, 10).value),
            f"{ws_cmp.cell(r, 12).value:.2f}x",
            f"{ws_cmp.cell(r, 13).value:.1f}x",
            f"{ws_cmp.cell(r, 14).value:.1f}x",
        ])
    add_styled_table(doc, cmp_hdrs, cmp_rows_out, bold_rows=[7, 8], total_rows=[8], font_size=7.7,
                     footnote="Source: Yahoo Finance & SEC filings as of 2026-11-27 (PJT_Financial_Model_2026-11-30.xlsx). Jefferies (JEF, 9.0x NTM P/E) excluded from EV stats due to trading balance sheet.")

    # Blended Valuation Summary Table (pulled directly from Valuation Summary tab!)
    add_h2(doc, "Blended 12-Month Target Price Reconciliation & Football Field")
    vs_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "vs. Spot"]
    vs_rows_out = []
    for r in range(6, 12):
        vs_rows_out.append([
            ws_val.cell(r, 1).value,
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_px(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    vs_rows_out.append(["Headline 12-Month Target Price (Rounded) — HOLD", "—", fmt_px(ws_val['C15'].value), "—", "100.0%", fmt_px(ws_val['C15'].value), f"{ws_val['C16'].value*100:+.1f}%"])
    add_styled_table(doc, vs_hdrs, vs_rows_out, bold_rows=[0, 1, 2, 5, 6], total_rows=[6], font_size=7.9,
                     footnote="Source: PJT_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Precedent M&A assigned 0% weight (takeover unlikely).")

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22: PJT Partners Valuation Football Field Across DCF, Boutique Peer Multiples & Scenario Targets.")

    # ==========================================================================
    # SECTION 12: CATALYSTS & RISK ASSESSMENT
    # ==========================================================================
    doc.add_page_break()
    add_h1(doc, "12. Catalysts & Comprehensive Risk Assessment")
    add_h2(doc, "Key Dated Catalysts (Next 12 Months)")
    add_bullet(doc, "**Early February 2027 — Q4 & Full-Year 2026 Earnings Release:** First full-year call with new CFO Arun Kalra; critical test of Q4 revenue rebound (~$569.7M modeled, +6.5% YoY) following Q3's timing dip, YE2026 partner count (~142E), and FY2027 compensation ratio commentary.")
    add_bullet(doc, "**Q1–Q2 2027 — Mega-Deal M&A Closings & Park Hill Continuation Vehicle Velocity:** Conversion of H1 2026's $1.3T announced mega-deal surge and clearing of buyer selectivity across 125+ active GP-led continuation vehicles.")
    add_bullet(doc, "**Quarterly 2027 — Capital Return Execution ($739.4M Remaining Authorization):** Deployment of excess cash toward Class A repurchases and cash-settled Partnership Unit exchanges to drive ~1.2%–1.5% net annual share count contraction.")
    add_bullet(doc, "**April / June 2027 — 2027 Proxy (DEF 14A) & Annual Meeting:** Updated partner ownership, compensation alignment, and CEO succession oversight.")

    add_h2(doc, "Investment Risk Factors (12 Distinct Risks Across 4 Categories)")
    render_md_lines(doc, extract_md_section(md_text, "## 9. Risk Assessment"), skip_tables=True)

    # ==========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # ==========================================================================
    add_h1(doc, "Appendix A: Data Sources & References")
    render_md_lines(doc, extract_md_section(md_text, "## 10. Data Sources & References"), skip_tables=True)

    # ==========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_h1(doc, "Appendix B: Disclosures & Important Disclaimers")
    add_body(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This research report draft and its accompanying financial model (`PJT_Financial_Model_2026-11-30.xlsx`) have been prepared strictly as an internal analytical work product for review, verification, and sign-off by **[ANALYST NAME — REVIEW REQUIRED]**. This document has NOT been approved for external publication, client distribution, or trade execution.")
    add_body(doc, "**NOT INVESTMENT ADVICE:** Nothing contained in this draft constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security or financial instrument. Forward-looking financial estimates, valuation multiples, discount rates, and scenario projections are tagged `[ASSUMPTION]` and involve substantial analytical judgment and market risk. Actual results for PJT Partners Inc. may differ materially from estimates.")
    add_body(doc, "**RATING DEFINITIONS (STANDARDIZED INSTITUTIONAL SCALE):** **Buy** = 12-month expected price return `>= +15.0%`; **Hold** = 12-month expected price return between `-10.0%` and `+15.0%`; **Sell** = 12-month expected price return `<= -10.0%`. Rating assigned as of November 30, 2026 (market anchor November 27, 2026): **Hold** (12-Month Target Price **$158.00** vs. Spot **$148.39**, implied price return **+6.5%**, total return **+7.2%**).")
    add_body(doc, "**ANALYST REVIEW & SIGN-OFF:** Prepared for Review By: **[ANALYST NAME — REVIEW REQUIRED]**  |  Review Date: **[DATE]**  |  Status: **PENDING HUMAN ANALYST APPROVAL**.")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX report to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
