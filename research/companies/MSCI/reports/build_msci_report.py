#!/usr/bin/env python3
"""
MSCI Inc. (NYSE: MSCI) — Institutional Initiating Coverage Report Assembly (DOCX)
Reads reconciled cached values directly from MSCI_Financial_Model_2026-11-28.xlsx (data_only=True)
and embeds all 20 300-DPI PNG charts (<= 6.0" width) generated in Task 4.

Output: research/companies/MSCI/reports/MSCI_Initiation_Report_2026-11-28.docx
"""

from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR   = Path("/home/antigravity/edipal/equity-research/research/companies/MSCI")
MODEL_PATH = BASE_DIR / "models" / "MSCI_Financial_Model_2026-11-28.xlsx"
CHART_DIR  = BASE_DIR / "reports" / "charts"
OUT_DOCX   = BASE_DIR / "reports" / "MSCI_Initiation_Report_2026-11-28.docx"

# Institutional Palette
C_NAVY  = RGBColor(0x1F, 0x4E, 0x79)
C_STEEL = RGBColor(0x2E, 0x75, 0xB6)
C_DARK  = RGBColor(0x1C, 0x28, 0x33)
C_GRAY  = RGBColor(0x59, 0x59, 0x59)
C_RED   = RGBColor(0x9C, 0x00, 0x06)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEX_NAVY   = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_ALT    = "F5F7FA"
HEX_KEY    = "BDD7EE"
HEX_ALERT  = "FCE4D6"
HEX_BORDER = "BFBFBF"

FONT_NAME = "Calibri"

def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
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

def add_hyperlink(paragraph, url, text):
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rPr.append(rFonts)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)

def add_toc_field(paragraph):
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)

def add_page_number_field(paragraph):
    run = paragraph.add_run()
    run.font.name = FONT_NAME
    run.font.size = Pt(8)
    run.font.color.rgb = C_GRAY
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    run._r.extend([fld1, instr, fld2, fld3])

def add_h1(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = C_NAVY
    return p

def add_h2(doc, text):
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r.font.size = Pt(11.0)
    r.font.bold = True
    r.font.color.rgb = C_STEEL
    return p

def add_body(doc, text, bold_prefix=None, space_after=5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = FONT_NAME
        rb.font.size = Pt(9.5)
        rb.font.bold = True
        rb.font.color.rgb = C_DARK
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r.font.size = Pt(9.5)
    r.font.color.rgb = C_DARK
    return p

def add_bullet(doc, lead, text, glyph="■ "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    rg = p.add_run(glyph)
    rg.font.name = FONT_NAME
    rg.font.size = Pt(8.5)
    rg.font.color.rgb = C_NAVY
    rl = p.add_run(lead)
    rl.font.name = FONT_NAME
    rl.font.size = Pt(9.5)
    rl.font.bold = True
    rl.font.color.rgb = C_DARK
    rt = p.add_run(text)
    rt.font.name = FONT_NAME
    rt.font.size = Pt(9.5)
    rt.font.color.rgb = C_DARK
    return p

def add_callout(doc, title, body, bg=HEX_ALT, border_col=HEX_NAVY):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.7)
    set_cell_bg(cell, bg)
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_col}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "\n")
    rt.font.name = FONT_NAME
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = C_NAVY if border_col == HEX_NAVY else C_RED
    rb = p.add_run(body)
    rb.font.name = FONT_NAME
    rb.font.size = Pt(9.0)
    rb.font.color.rgb = C_DARK
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)

def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_rows=None, font_size=8.2):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row (repeat across pages)
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_bg(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = C_WHITE

    for i, row_data in enumerate(rows):
        row = tbl.rows[1 + i]
        rPr = row._tr.get_or_add_trPr()
        rPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        bg = HEX_KEY if is_hl else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and str(val).startswith("Total"))
            r.font.color.rgb = C_NAVY if is_hl else C_DARK

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)
    return tbl

def add_chart(doc, fname, caption, width_in=5.85):
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = FONT_NAME
    rc.font.size = Pt(9.0)
    rc.font.bold = True
    rc.font.color.rgb = C_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    p_img.add_run().add_picture(str(CHART_DIR / fname), width=Inches(min(width_in, 6.0)))

def load_cached_model():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    return {
        "rev": wb["Revenue Model"],
        "is":  wb["Income Statement"],
        "cf":  wb["Cash Flow Statement"],
        "bs":  wb["Balance Sheet"],
        "sc":  wb["Scenarios"],
        "wa":  wb["WACC"],
        "dcf": wb["DCF"],
        "cmp": wb["Comparable Companies"],
        "val": wb["Valuation Summary"],
    }

def fmt_c(v, dec=1):
    if v is None: return "-"
    if v < 0: return f"(${abs(v):,.{dec}f})"
    return f"${v:,.{dec}f}"

def fmt_p(v, dec=1, plus=False):
    if v is None: return "-"
    s = f"{v*100:+.{dec}f}%" if plus else f"{v*100:.{dec}f}%"
    return s

def fmt_m(v):
    if v is None: return "-"
    return f"{v:.1f}x"

def build_report():
    m = load_cached_model()
    ws_is, ws_cf, ws_bs, ws_rev = m["is"], m["cf"], m["bs"], m["rev"]
    ws_wa, ws_dcf, ws_cmp, ws_val = m["wa"], m["dcf"], m["cmp"], m["val"]

    cur_px    = float(ws_wa["C7"].value)
    tgt_px    = float(ws_val["D10"].value)
    imp_ret   = float(ws_val["G10"].value)
    tot_ret   = float(ws_val["D12"].value)
    rating    = str(ws_val["D13"].value)
    mcap      = float(ws_wa["C12"].value)
    ev        = float(ws_cmp["F20"].value)
    wacc      = float(ws_wa["C24"].value)
    dil_shs   = float(ws_wa["C11"].value)

    doc = Document()

    # Configure Page Setup (Letter, 0.75" margins -> 7.0" printable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run(f"MSCI Inc. (NYSE: MSCI) — Initiating Coverage | Rating: {rating} | Target: ${tgt_px:.2f} | November 28, 2026")
        rh.font.name = FONT_NAME
        rh.font.size = Pt(8)
        rh.font.color.rgb = C_GRAY

        # Running Footer (Pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf.font.name = FONT_NAME
        rf.font.size = Pt(8)
        rf.font.color.rgb = C_GRAY
        add_page_number_field(ftr)

        # Page 1 Footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | See Appendix C for Mandatory Disclosures")
        rff.font.name = FONT_NAME
        rff.font.size = Pt(8)
        rff.font.bold = True
        rff.font.color.rgb = C_RED

    # Base Normal style
    doc.styles["Normal"].font.name = FONT_NAME
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top DRAFT Banner
    ban = doc.add_table(rows=1, cols=1)
    ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = ban.cell(0, 0)
    bc.width = Inches(7.0)
    set_cell_bg(bc, HEX_ALERT)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = FONT_NAME
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = C_RED

    # Masthead Table (Company & Rating Box)
    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mh.cell(0, 0), mh.cell(0, 1)
    c_left.width, c_right.width = Inches(4.5), Inches(2.5)
    set_cell_bg(c_left, HEX_NAVY)
    set_cell_bg(c_right, "153756")
    set_cell_margins(c_left, top=90, bottom=90, left=120, right=90)
    set_cell_margins(c_right, top=90, bottom=90, left=90, right=120)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
    r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = FONT_NAME, Pt(8.5), True, RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("MSCI Inc. (NYSE: MSCI)\n")
    r2.font.name, r2.font.size, r2.font.bold, r2.font.color.rgb = FONT_NAME, Pt(17), True, C_WHITE
    r3 = pl.add_run("Wide-Moat Global Benchmark Monopoly Fully Priced in a 4.9% Rate World; Initiate at HOLD")
    r3.font.name, r3.font.size, r3.font.italic, r3.font.color.rgb = FONT_NAME, Pt(9.5), True, RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    for txt, sz, bld, col in [
        (f"RATING: {rating}\n", 13, True, RGBColor(0xFF, 0xD9, 0x66)),
        (f"12M Price Target: ${tgt_px:.2f}\n", 11, True, C_WHITE),
        (f"Current Price: ${cur_px:.2f} (Nov 27, 2026)\n", 8.5, False, RGBColor(0xD9, 0xE1, 0xF2)),
        (f"Implied Return: {fmt_p(imp_ret,1,True)} Price / {fmt_p(tot_ret,1,True)} Total\n", 8.5, True, C_WHITE),
        ("Preferred Buy Entry: $550 – $565", 8.0, False, RGBColor(0xBD, 0xD7, 0xEE)),
    ]:
        rr = pr.add_run(txt)
        rr.font.name, rr.font.size, rr.font.bold, rr.font.color.rgb = FONT_NAME, Pt(sz), bld, col

    # Metadata & Key Market Data Strip
    meta_rows = [[
        "Report Date: Nov 28, 2026\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]\nSector: Financials / Market Data & Benchmarks",
        f"Market Cap (Diluted): ${mcap/1000:.2f}B ({dil_shs:.2f}M shs)\nEnterprise Value: ${ev/1000:.2f}B (Gross Debt $6.76B)\n52-Week Range: $501.08 – $681.04 | Beta: 1.15",
        f"Annualized Dividend: $8.20/sh (1.29% Yield)\nLTM Rev / GAAP EBITDA: $3,432M / $2,108M (61.4%)\nWACC: {wacc*100:.2f}% | Scenario Range: $416 / $632 / $848"
    ]]
    mt = doc.add_table(rows=1, cols=3)
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(mt)
    for j in range(3):
        cell = mt.cell(0, j)
        cell.width = Inches(2.33)
        set_cell_bg(cell, HEX_ALT)
        set_cell_margins(cell, top=55, bottom=55, left=70, right=70)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(meta_rows[0][j])
        r.font.name, r.font.size, r.font.color.rgb = FONT_NAME, Pt(8.0), C_DARK

    # Page 1 Investment Highlights (4 bullets)
    p_ih = doc.add_paragraph()
    p_ih.paragraph_format.space_before = Pt(6)
    p_ih.paragraph_format.space_after = Pt(3)
    rih = p_ih.add_run("INVESTMENT HIGHLIGHTS")
    rih.font.name, rih.font.size, rih.font.bold, rih.font.color.rgb = FONT_NAME, Pt(10.5), True, C_NAVY

    add_bullet(doc, "Unmatched 5.0/5.0 Global Benchmark Monopoly: ",
        "Roughly $23 trillion in institutional AUM is benchmarked to MSCI indexes (~$15T active, ~$8T indexed), including a record $2,905B (+31.4% YoY) in linked equity ETFs. Consolidated retention reached 95.0% in Q3 2026 (97.1% in Index; ~98% among asset managers), driving $3,572M in annualized Run Rate (+12.1% YoY).")
    add_bullet(doc, "Elite Earnings Quality & Disciplined AI Reinvestment: ",
        "MSCI delivered 61.4% LTM GAAP EBITDA margins ($2,108M) while uniquely keeping stock-based compensation ($126M LTM) inside Adjusted EBITDA. On the Q3 2026 call, CEO Henry Fernandez pledged 'no margin expansion,' opting to reinvest AI efficiency gains (flat headcount of 6,259 despite four 2026 acquisitions) into Private Markets, Custom Indexing, and Physical Climate Risk.")
    add_bullet(doc, "Full Valuation in a 4.93% US 10Y Treasury Regime Caps Near-Term Upside: ",
        "At $637.41 (24.9x LTM GAAP EBITDA; 27.8x FY2027E Adj. EPS; 3.9% FY27E FCF yield), MSCI prices in ~10% multi-year revenue compounding. Our 60% 10-Year DCF (WACC 9.43%, Perp $513.96 / Exit $694.92) and 40% Quality-Adjusted Comps ($663 EV/EBITDA, $630 P/E) yield a $631.99 target (-0.9% price / +0.4% total return) — warranting a HOLD rating.")
    add_bullet(doc, "Asymmetric ABF Drawdown Risk & Disciplined $550–$565 Entry Zone: ",
        "Asset-Based Fees ($915.9M LTM, 26.7% of revenue) carry ~85%+ incremental margins, creating downside skew in an equity bear market (Bear Target $415.77, -34.8% vs. Bull $848.34, +33.1%). We recommend awaiting pullbacks to $550–$565 — aligning with MSCI's own Q3 2026 repurchase average ($561.81).")

    # Page 1 Figure 1 (compact height so Page 1 tearsheet fits cleanly!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1: MSCI Inc. 3-Year Stock Price Performance vs. S&P 500 (Dec 2023 – Nov 2026)", width_in=5.55)

    # Page 1 Summary Financial Table (FY24A - FY28E directly from recalculated model)
    p_sf = doc.add_paragraph()
    p_sf.paragraph_format.space_before = Pt(2)
    p_sf.paragraph_format.space_after = Pt(2)
    p_sf.paragraph_format.keep_with_next = True
    rsf = p_sf.add_run("SUMMARY FINANCIAL MODEL & VALUATION METRICS (USD MILLIONS, EXCEPT PER SHARE)")
    rsf.font.name, rsf.font.size, rsf.font.bold, rsf.font.color.rgb = FONT_NAME, Pt(9.0), True, C_NAVY

    p1_cols = [5, 6, 8, 9, 10] # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Metric (Base Case)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Operating Revenues ($M)"] + [fmt_c(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_c(ws_is.cell(17, c).value) for c in p1_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, Incl. SBC)"] + [fmt_c(ws_is.cell(19, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_c(ws_is.cell(29, c).value, 2) for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($/sh)"] + [fmt_c(ws_is.cell(37, c).value, 2) for c in p1_cols],
        ["Free Cash Flow ($M)"] + [fmt_c(ws_cf.cell(23, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (at $637.41)"] + [fmt_m(ev / float(ws_is.cell(19, c).value)) for c in p1_cols],
        ["P / E (Adjusted EPS, at $637.41)"] + [fmt_m(cur_px / float(ws_is.cell(37, c).value)) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.5, 0.9, 0.9, 0.9, 0.9, 0.9], right_align_from=1, highlight_rows=[0, 6, 7], font_size=7.8)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE ROADMAP
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    add_toc_field(p_toc)
    add_body(doc, "Note: In Microsoft Word, right-click the Table of Contents field and select 'Update Field' to refresh dynamic page numbers. Section guide below reflects report architecture.", space_after=6)

    toc_guide = [
        ["Section 1", "Investment Thesis, Rating Rationale & Catalyst Roadmap", "Core HOLD thesis, 5 investment pillars, Bear/Base/Bull asymmetry, catalysts"],
        ["Section 2", "Company Overview, History & Executive Governance (Company 101)", "Origins (1969–2026), 2026 M&A, executive bios (Fernandez, Wiechmann, Munari, Mina)"],
        ["Section 3", "Segment Economics, Products & Go-to-Market Architecture", "Index, Analytics, Sustainability & Climate, Private Assets, ETF AUM & Retention"],
        ["Section 4", "Industry Dynamics, Competitive Moat & TAM Runway", "Active-to-passive, private markets indexation, AI moat, 7-peer benchmarking"],
        ["Section 5", "Comprehensive Risk Assessment (11 Categorized Risks)", "BlackRock concentration, ABF drawdown, fee compression, ESG, leverage, governance"],
        ["Section 6", "Financial Analysis, 3-Statement Projections & Capital Allocation", "IS, BS (negative book equity explained), CF, FCF conversion, debt maturity wall"],
        ["Section 7", "Valuation Analysis — WACC, 10-Year DCF & Peer Comps", "9.43% gross-cap WACC, 10Y DCF bridge, 5x5 sensitivities, Comps, Football Field"],
        ["Appendix A–C", "Operating KPIs, Verified Data Sources & Mandatory Disclosures", "Quarterly ETF AUM, primary SEC EDGAR hyperlinks, research integrity disclosures"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Topics Covered"], toc_guide, col_widths=[1.0, 2.7, 3.3], right_align_from=99, font_size=8.3)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, RATING RATIONALE & CATALYSTS
    # =========================================================================
    add_h1(doc, "1. Investment Thesis, Rating Rationale & Catalyst Roadmap")
    add_body(doc,
        f"We initiate coverage of MSCI Inc. (NYSE: MSCI) with a {rating} rating and a 12-month price target of ${tgt_px:.2f}, implying {fmt_p(imp_ret,1,True)} share price return and {fmt_p(tot_ret,1,True)} total return (including MSCI's $8.20/share annualized dividend, 1.29% yield) from the November 27, 2026 closing price of ${cur_px:.2f}. Our target price blends 60% weight on a two-stage 10-year Discounted Cash Flow (DCF) model (35% Exit Multiple at 20.0x Year-10 EBITDA = $694.92; 25% Perpetuity Growth at 3.25% g = $513.96; WACC 9.43%) and 40% weight on quality-adjusted public comparable multiples (25% FY2027E EV/EBITDA at 22.5x = $663.24; 15% FY2027E Adjusted P/E at 27.5x = $629.79).")
    add_body(doc,
        "Our HOLD rating reflects disciplined valuation rather than skepticism toward MSCI's franchise. Few public companies match MSCI's two-sided benchmark network effect (~$23 trillion benchmarked AUM, 97.1% Index retention), 61.4% GAAP EBITDA margins (treating stock-based compensation honestly as an operating expense), or structural negative working capital ($1.04 billion deferred revenue). However, at 24.9x LTM GAAP EBITDA and 27.8x FY2027E Adjusted EPS in a 4.93% US 10-year Treasury yield environment, investors are paying full price for ~10% multi-year revenue compounding while absorbing near-term reinvestment headwinds (CEO Fernandez explicitly stating 'no margin expansion' on the Q3 2026 call) and cyclical equity drawdown risk on $915.9 million of LTM Asset-Based Fees. We would turn opportunistic buyers on pullbacks toward $550–$565, where implied return crosses our +15% Buy threshold and aligns with management's Q3 2026 repurchase price ($561.81).")

    add_callout(doc,
        "KEY ANALYTICAL INSIGHT — CEO HENRY FERNANDEZ'S AI REINVESTMENT PLEDGE (Q3 2026 CALL, OCT 20, 2026)",
        "\"The answer is no margin expansion. In the past, one of the biggest problems of MSCI is that we've had an enormous number of very attractive organic investments that we haven't been able to fund because we didn't want to touch the margin. Now with AI, which I call it a godsend, we have an incredibly positive algorithm. I would rather see a company double or triple the size in 10 years compared to what it would otherwise be if we let the margin rise.\" — We model conservative GAAP EBIT margin progression (55.7% FY26E to 57.2% FY31E) directly honoring management's reinvestment policy.")

    add_h2(doc, "1.1 Bear / Base / Bull Risk-Reward Asymmetry")
    add_body(doc,
        "Running our live workbook scenario selector highlights an essentially balanced 1:1 upside-to-downside skew at $637.41: our Bull Case ($848.34, +33.1%) requires sustained non-U.S. equity appreciation, accelerating First Street physical climate risk adoption, and 18%–20% Private Capital Solutions compounding; conversely, our Bear Case ($415.77, -34.8%) models a -10% FY2027E global equity drawdown cutting Asset-Based Fees alongside active asset-manager budget tightening and ESG churn.")
    sc_tbl = [
        ["Bear Case (Case = 1)", "$3,609.3M", "$4,160.4M (3.3%)", "53.4%", "$22.46", "$317.95", "$415.77", "-34.8% (SELL)"],
        ["Base Case (Case = 2)", "$3,913.9M", "$5,617.9M (9.7%)", "57.2%", "$35.88", "$604.44", "$631.99", "-0.9% (HOLD)"],
        ["Bull Case (Case = 3)", "$4,056.1M", "$6,745.5M (13.8%)", "59.7%", "$47.58", "$912.59", "$848.34", "+33.1% (BUY)"],
    ]
    add_styled_table(doc, ["Scenario", "FY27E Rev", "FY31E Rev (5Y CAGR)", "FY31E EBIT%", "FY31E EPS", "Blend DCF", "12M Target", "Implied Return"],
                     sc_tbl, col_widths=[1.25, 0.8, 1.15, 0.72, 0.72, 0.78, 0.78, 0.8], right_align_from=1, highlight_rows=[1], font_size=7.9)
    add_chart(doc, "chart_14_scenario_revenue_eps.png", "Figure 13: Bear / Base / Bull Scenario Trajectories — Revenue ($M) & GAAP Diluted EPS (FY2026E–FY2031E)")

    add_h2(doc, "1.2 Key Upcoming Catalysts (Next 12 Months)")
    add_bullet(doc, "Q4 2026 Earnings & FY2027 Guidance (Late January 2027): ", "Critical checkpoint on FY2027 OpEx reinvestment envelope, initial First Street physical climate revenue ramp, and expected ~10%–12% annual dividend increase.")
    add_bullet(doc, "Private Markets Indexation Launches (H1 2027): ", "Commercial rollout of secondary private-company reference indexes powered by April 2026 acquisition PM Insights (ApeVue) alongside Burgiss/Vantager AI workflows.")
    add_bullet(doc, "US 10-Year Treasury Yield Trajectory & Equity Flows (Ongoing): ", "Every 50 bps decline in WACC adds +$55/sh to Perpetuity DCF and +$31/sh to Exit Multiple DCF; conversely, international equity pullbacks directly swing quarterly ABF revenues.")

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW, HISTORY & EXECUTIVE GOVERNANCE (COMPANY 101)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview, History & Executive Governance")
    add_h2(doc, "2.1 Business Overview & Global Footprint")
    add_body(doc,
        "MSCI Inc. (headquartered at 7 World Trade Center, New York, NY; SEC CIK 0001408198) is the premier institutional provider of global equity benchmarks, multi-asset portfolio risk analytics, sustainability and climate intelligence, and private-market transparency data. Serving over 7,000 institutional clients across 100+ countries, MSCI generated $3,432.4 million in LTM Q3 2026 operating revenues (+12.3% YoY; FY2025: $3,134.5 million, +9.7% YoY), deriving 55.1% of revenues outside the Americas (39.6% EMEA, 15.5% Asia & Australia, 44.9% Americas per FY2025 Form 10-K Note 13). MSCI employs 6,259 professionals as of September 30, 2026 — 71% located in emerging-market operating hubs (Mumbai, Pune, Monterrey, Budapest, Manila) — enabling software-like margins alongside rapid AI-assisted product delivery.")

    add_h2(doc, "2.2 Six Decades of Standard-Setting & Strategic M&A (1969–2026)")
    add_body(doc,
        "MSCI's market dominance reflects 57 years of continuous benchmark leadership augmented by disciplined category-defining acquisitions. Originating in 1969 when Capital International launched the first non-U.S. global stock indexes (later MSCI EAFE and MSCI World), Morgan Stanley acquired licensing rights in 1986 and pioneered the MSCI Emerging Markets Index in 1988. Incorporated in 1998 under CEO Henry A. Fernandez, MSCI acquired equity factor pioneer Barra in 2004 ($816 million), completed its NYSE IPO in November 2007 at $18.00/share (a >35x return excluding dividends), separated fully from Morgan Stanley in 2009, and acquired RiskMetrics in 2010 ($1.55 billion, forming modern Analytics and ESG). Subsequent landmark deals built MSCI's private-markets franchise: IPD (2012, $125M), Carbon Delta (2019), Real Capital Analytics (2021, $950M), The Burgiss Group (2023, $697M for remaining 66% stake covering $15T+ private fund data) and Trove Research (2023), and Foxberry (2024, $27.5M custom indexing).")
    add_body(doc,
        "During 2026, MSCI executed an accelerated AI-First product transformation (launching MSCI Connector for Claude for Financial Advisors and an AI Model Creation Factory) paired with four targeted tuck-in acquisitions totaling $218.0 million in purchase price (Q3 2026 Form 10-Q Note 5): Vantager (Feb 27, 2026 — AI private-markets due diligence), Compass Financial Technologies (Mar 2, 2026 — multi-asset index calculation), ApeVue / PM Insights (Apr 6, 2026 — daily private-company secondary pricing; combined $95.4M for the first three deals), and First Street Technology (Aug 3, 2026 — $122.6M net of cash plus up to $130M 2-year earnout for physics-based physical climate hazard analytics).")
    add_chart(doc, "chart_06_company_milestones.png", "Figure 6: MSCI Strategic Evolution & Landmark M&A Timeline (1969–2026)")

    add_h2(doc, "2.3 Executive Leadership Team & Corporate Governance")
    add_body(doc,
        "MSCI combines exceptional executive continuity with rare founder-like equity alignment. Per the 2026 Definitive Proxy Statement (DEF 14A, filed March 11, 2026), all executive officers and directors collectively own 2,755,787 shares (3.76% of shares outstanding), while 10 of 11 directors (90.9%) are independent under Lead Independent Director Robert G. Ashe (former Cognos CEO / IBM GM). Following the planned March 1, 2026 retirement of longtime President & COO Baer Pettit, MSCI elevated Jorge Mina to COO and Alvise Munari to Chief Product Officer while Henry Fernandez resumed the President title:")
    add_bullet(doc, "Henry A. Fernandez — Chairman, Chief Executive Officer & President (Age 67): ",
        "CEO since 1998 and Chairman since 2007 (28-year tenure). Former Morgan Stanley Managing Director, private equity founder (Hispaniola Group), and Nicaraguan diplomat; B.A. Georgetown, M.B.A. Stanford GSB, doctoral studies at Princeton. Beneficially owns 2,256,694 shares (3.08%, ~$1.44B) and bought shares on the open market in Dec 2025, Feb 2026, and May 2026. Key watchpoint: long-term CEO succession planning at age 67.")
    add_bullet(doc, "Andrew C. Wiechmann — Chief Financial Officer (Age 46): ",
        "CFO since Sept 2020; joined MSCI in 2012 after 9 years in Morgan Stanley financial technology investment banking; B.A. Physics & Economics, Hamilton College. Architect of MSCI's RCA, Burgiss, Foxberry, and 2026 acquisitions, 3.0x–3.5x leverage framework, and $4.4B opportunistic buyback program since Jan 2024. Owns 26,646 shares (~$17.0M).")
    add_bullet(doc, "Alvise J. Munari — Chief Product Officer & Head of Client Segments (Age 59): ",
        "Joined MSCI in 2020 as Head of EMEA Client Coverage; previously Global Head of Equity Derivatives Distribution at Morgan Stanley plus senior roles at Merrill Lynch and Goldman Sachs; D.Phil. Mathematics, University of Oxford. Spearheading record recurring net new sales growth (+74% EMEA, +36% APAC, +26% Americas in Q3 2026). Owns 43,732 shares (~$27.9M).")
    add_bullet(doc, "Jorge Mina — Chief Operating Officer, Chief Transformation Officer & Head of Analytics: ",
        "Appointed COO in Nov 2025; founding member of RiskMetrics Group (acquired 2010); B.A. Actuarial Sciences (ITAM), M.S. Financial Mathematics (University of Chicago). Leads MSCI's enterprise AI rollout (majority of staff using AI daily, holding headcount flat at 6,259 despite four acquisitions) and cloud-native Analytics transformation.")

    # =========================================================================
    # SECTION 3: SEGMENT ECONOMICS, PRODUCTS & GO-TO-MARKET
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Segment Economics, Products & Go-to-Market Architecture")
    add_body(doc,
        "MSCI operates four reporting segments across three revenue types: Recurring Subscriptions (70.6% LTM), Asset-Based Fees (26.7% LTM), and Non-Recurring Revenues (2.8% LTM). Because annual subscription contracts are billed upfront, MSCI carries $1,036.7 million in current deferred revenue (Sep 30, 2026), creating structural negative working capital and >115%–130% CFO/Net Income conversion.")

    seg_rows = [
        ["Index — Recurring Subscriptions", "$723.5", "$807.2", "$882.4", "$957.9", "$1,033.1", "30.1%", "77.0%*", "97.1%"],
        ["Index — Asset-Based Fees (ABF)", "$528.9", "$591.2", "$657.5", "$770.7", "$915.9", "26.7%", "(Index)", "—"],
        ["Index — Non-Recurring", "$50.8", "$53.4", "$56.3", "$58.2", "$70.0", "2.0%", "(Index)", "—"],
        ["Total Index Segment", "$1,303.2", "$1,451.8", "$1,596.1", "$1,786.8", "$2,019.0", "58.8%", "77.0%", "97.1%"],
        ["Analytics", "$576.1", "$616.0", "$675.1", "$714.4", "$752.7", "21.9%", "45.0%", "94.3%"],
        ["Sustainability & Climate", "$228.3", "$287.6", "$326.6", "$353.9", "$367.8", "10.7%", "38.5%", "91.0%"],
        ["All Other — Private Assets", "$141.0", "$173.6", "$258.3", "$279.3", "$292.8", "8.5%", "22.2%", "94.2%"],
        ["Total Operating Revenues", "$2,248.6", "$2,528.9", "$2,856.1", "$3,134.5", "$3,432.4", "100.0%", "61.2%", "95.0%"],
    ]
    add_styled_table(doc, ["Segment / Type ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "LTM Mix", "9M26 Adj. EB%", "Q3 26 Ret."],
                     seg_rows, col_widths=[1.85, 0.65, 0.65, 0.65, 0.65, 0.72, 0.58, 0.65, 0.60], right_align_from=1, highlight_rows=[3, 7], font_size=7.7)

    add_h2(doc, "3.1 Segment-by-Segment Operating Deep-Dive")
    add_bullet(doc, "Index (58.8% LTM Revenue; 77.0% 9M26 Adj. EBITDA Margin; ~73% of Group EBITDA): ",
        "MSCI calculates 239,000+ daily equity indexes (ACWI, World, EAFE, Emerging Markets). Recurring Index subscriptions ($1,033M LTM, +11.7% Q3 organic Run Rate, 97.1% retention) monetize active managers, asset owners, and hedge funds, while Asset-Based Fees ($916M LTM, +26.0% in 9M26, ~$1.0B Run Rate) collect basis-point royalties on $2,905B of linked equity ETFs (+31.4% YoY; $76B Q3 net inflows) plus listed futures on ICE/SGX. Average ETF fees ticked down from 2.41 bps (Q3 25) to 2.28 bps (Q3 26) via breakpoint tiering, yet volume growth vastly outpaced fee compression. Foxberry (custom indexing), Compass (multi-asset), and PM Insights (private company indexes) expand the long-term Index runway.")
    add_bullet(doc, "Analytics (21.9% LTM Revenue; 45.0% 9M26 Adj. EBITDA Margin): ",
        "Mission-critical factor risk and multi-asset portfolio engines (BarraOne, Barra PortfolioManager, RiskManager, MSCI Wealth Manager). 97.9% recurring with 94.3% retention and $793.5M Run Rate (+7.5% organic; Q3 recurring net new sales +63% YoY). Cloud-native refactoring and MSCI Connector (embedding Barra analytics into Claude for Financial Advisors) are reigniting growth in wealth management and hedge funds.")
    add_bullet(doc, "Sustainability & Climate (10.7% LTM Revenue; 38.5% 9M26 / 40.8% Q3 Adj. EBITDA Margin): ",
        "ESG Ratings, transition climate analytics, and carbon-credit ratings (Trove). Organic growth decelerated to +2.2% in Q3 2026 ($384.8M Run Rate, 91.0% retention) amid U.S. anti-ESG sentiment and European regulatory fatigue. Management protected profitability (>40% Q3 margin) and acquired First Street Technology ($122.6M net, Aug 2026) to pivot toward financially material, apolitical physical climate hazard pricing for insurers, banks, and real-asset owners.")
    add_bullet(doc, "All Other — Private Assets (8.5% LTM Revenue; 22.2% 9M26 Adj. EBITDA Margin): ",
        "Houses Private Capital Solutions (PCS — Burgiss + Vantager) and Real Assets (RCA + IPD), totaling $310.9M Run Rate (+8.9% YoY, 94.2% retention). Performance is sharply bifurcated: PCS is surging at +19% Run Rate growth on institutional LP/GP demand for private-equity and private-credit transparency, whereas Real Assets grew +2% organically due to elevated interest rates suppressing commercial real estate (CRE) transaction volumes.")

    add_chart(doc, "chart_03_revenue_by_segment.png", "Figure 3: Operating Revenue Trajectory by Segment ($M, FY2022A–FY2031E)")
    add_chart(doc, "chart_05_revenue_type_mix.png", "Figure 5: Revenue Composition — Recurring Subscriptions vs. Asset-Based Fees (%)")
    add_chart(doc, "chart_07_retention_and_run_rate.png", "Figure 7: Q3 2026 Annualized Run Rate ($M) & Retention Rate (%) by Segment")
    add_chart(doc, "chart_08_etf_aum_and_bps_fee.png", "Figure 8: Equity ETF AUM Linked to MSCI ($B) & Average Fee Realization (bps)")
    add_chart(doc, "chart_04_revenue_by_geography.png", "Figure 4: Geographic Revenue Disaggregation — Americas, EMEA & Asia-Pacific ($M)")

    add_h2(doc, "3.2 Customer Base & BlackRock Symbiosis")
    add_body(doc,
        "MSCI serves 7,000+ institutional clients spanning asset managers, asset owners, wealth managers, hedge funds, banks, and exchanges. BlackRock, Inc. is MSCI's sole >10% customer, accounting for 10.2% of FY2025 consolidated revenue (primarily iShares ETF ABF fees under a long-term master licensing framework extending through 2030). Switching flagship ETFs (such as EFA, EEM, or URTH) away from MSCI would trigger client mandate disruptions, tracking error, and institutional liquidity friction, creating a durable mutual dependency despite BlackRock's strong fee-tier negotiating leverage.")

    # =========================================================================
    # SECTION 4: INDUSTRY DYNAMICS, COMPETITIVE MOAT & TAM
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Industry Dynamics, Competitive Landscape & TAM Opportunity")
    add_h2(doc, "4.1 Secular Tailwinds & Generative AI as a Moat Multiplier")
    add_body(doc,
        "Five structural secular forces support MSCI's multi-decade compounding: (1) ongoing active-to-passive migration and global ETF proliferation (surpassing $15T globally), (2) international and emerging-market equity re-allocation where MSCI commands >65% cross-border ETF share, (3) institutionalization and 'indexation' of the $15T+ private markets ecosystem, (4) wealth-management custom/direct indexing personalization, and (5) generative/agentic AI. Crucially, large language models cannot replicate proprietary benchmark constituent weights, licensed ETF IP, or LP-contributed private-fund cash-flow databases (Burgiss). Instead, AI lowers MSCI's internal engineering and data-ingestion cost while increasing demand for trusted, machine-readable ground-truth feeds via APIs and connectors.")

    add_h2(doc, "4.2 Sources of MSCI's 5.0 / 5.0 Wide Economic Moat")
    add_body(doc,
        "MSCI's economic moat rests on four reinforcing pillars: (1) a two-sided benchmark network effect linking asset owners, active managers, ETF issuers, and derivatives exchanges; (2) extreme workflow switching costs across Barra risk compliance and regulatory attribution engines; (3) irreplicable multi-decade proprietary historical datasets (55+ years of indexes, 50 years of Barra factor matrices, RCA CRE ledgers, Burgiss private-fund cash flows); and (4) best-in-class pricing power (3%–5% annual subscription escalators plus ~85%–90% incremental margins in Index). As illustrated in Figure 15, MSCI occupies the coveted upper-right quadrant of the financial information peer group — combining top-quartile LTM organic revenue growth (12.3%) with the #1 EBITDA margin (61.4%, +950 bps above the 51.9% peer median).")

    add_chart(doc, "chart_15_tam_penetration.png", "Figure 14: Total Addressable Market Opportunity (~$38B TAM vs. $3.43B LTM Penetration)")
    add_chart(doc, "chart_16_competitive_positioning.png", "Figure 15: Competitive Positioning Matrix — LTM Revenue Growth (%) vs. LTM EBITDA Margin (%)")

    # =========================================================================
    # SECTION 5: RISK ASSESSMENT (11 CATEGORIZED RISKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "5. Comprehensive Risk Assessment")
    add_body(doc,
        "Despite MSCI's premier franchise quality, investors must weigh 11 material risks across Company-Specific, Industry/Competitive, Financial, and Macro/Regulatory categories — several of which directly motivate our disciplined HOLD rating at $637.41:")

    risk_rows = [
        ["Company", "1. BlackRock Client Concentration", "High / Low-Mod", "10.2% of FY25 revenue (iShares ETFs); strong negotiating leverage over fee tiering on renewal."],
        ["Company", "2. CEO Succession & Key-Person Risk", "Mod-High / Mod", "CEO Henry Fernandez (age 67) resumed President role post Baer Pettit's Mar 2026 retirement."],
        ["Company", "3. S&C Deceleration & M&A Integration", "Moderate / High", "S&C organic growth slowed to +2.2% (91.0% retention); $218M in 2026 deals + $130M First Street earnout."],
        ["Company", "4. Reinvestment Capping Margin Upside", "Moderate / High", "Explicit 'no margin expansion' AI reinvestment pledge limits near-term EBITDA margin beats."],
        ["Industry", "5. ETF Fee Compression & Self-Indexing", "Mod-High / High", "Avg ETF fee slipped 2.41 to 2.28 bps YoY; asset managers periodically weigh self-indexing/FTSE/Solactive."],
        ["Industry", "6. Private Markets Competition", "Moderate / Mod-High", "BlackRock (acquired Preqin), S&P Global, Morningstar (PitchBook), and Bloomberg target private data."],
        ["Industry", "7. Index Governance & Geopolitics", "Moderate / Mod", "Sovereign market classification rulings (China/EM/Indonesia) invite political and regulatory scrutiny."],
        ["Financial", "8. Leverage & Negative Book Equity", "Moderate / Low-Mod", "$6,760M gross debt (3.2x EBITDA), ($3.02B) book deficit; 2029–2033 refinancing at higher coupons."],
        ["Financial", "9. Discount-Rate Multiple Sensitivity", "High / Mod-High", "At 27.8x Fwd P/E & 4.93% US 10Y yield, +50 bps WACC trims Perpetuity DCF by -$47/sh (-9%)."],
        ["Macro", "10. Equity Drawdown ABF Sensitivity", "High / Moderate", "26.7% of LTM revenue tied to ABF (~85% incremental margin); bear market directly cuts EPS 10%–15%."],
        ["Macro", "11. FX Volatility & Global Tax Shifts", "Low-Mod / Mod", "55.1% non-Americas revenue; Pillar Two / tax changes post Q1 2026 one-time $88M discrete tax benefit."],
    ]
    add_styled_table(doc, ["Category", "Risk Factor", "Impact / Prob.", "Analytical Assessment & Mitigation"],
                     risk_rows, col_widths=[0.78, 1.85, 0.92, 3.45], right_align_from=99, font_size=7.8)

    # =========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, 3-STATEMENT MODEL & CAPITAL ALLOCATION
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "6. Financial Analysis, 3-Statement Projections & Capital Allocation")
    add_h2(doc, "6.1 Revenue Trajectory & Margin Profile (FY2022A–FY2031E)")
    add_body(doc,
        "In our Base Case (linked live to Scenarios Case = 2), consolidated operating revenues expand from $3,134.4M in FY2025A to $3,542.0M in FY2026E (+13.0% YoY, anchored to 9M26 actuals of $2,609.8M +12.9% and $3,572M Q3 Run Rate) and reach $5,617.9M by FY2031E — a durable 9.7% 5-year CAGR (FY2026E–FY2031E). Index remains the anchor (growing ~9.5%–11.5%), while Private Assets (+13.0% mid-pace) and Analytics (+7.5%) steadily diversify the top line. Honoring management's Q3 2026 reinvestment commitment, we model FY2026E total OpEx at $1,569.1M (tracking the upper end of guidance $1,535–$1,575M) and modest operating leverage thereafter: GAAP Operating Margin rises gradually from 55.7% (FY2026E) to 57.2% (FY2031E), with GAAP EBITDA Margin expanding from 61.4% to 62.6%. Diluted EPS compounds at 12.3% annually (GAAP: $20.13 FY26E to $35.88 FY31E; Adjusted: $20.00 FY26E to $37.64 FY31E), amplified by ~1.5–2.0 million shares retired annually via organic buybacks.")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2: Consolidated Operating Revenues ($M) & YoY Growth (%) (FY2022A–FY2031E)")
    add_chart(doc, "chart_10_profitability_margins.png", "Figure 9: Gross, GAAP EBITDA & GAAP Operating Margin Profile (FY2022A–FY2031E)")
    add_chart(doc, "chart_11_segment_ebitda_margins.png", "Figure 10: Segment Non-GAAP Adjusted EBITDA Margin Comparison (FY2025A vs. 9M 2026A)")

    # Income Statement Summary Table (FY23A, FY24A, FY25A, FY26E, FY27E, FY29E, FY31E)
    add_h2(doc, "6.2 Consolidated Income Statement Summary (Base Case)")
    t_cols = [4, 5, 6, 8, 9, 11, 13]
    is_hdr = ["Income Statement ($M, ex-EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY29E", "FY31E"]
    is_rows = [
        ["Operating Revenues"] + [fmt_c(ws_is.cell(6, c).value) for c in t_cols],
        ["  YoY Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in t_cols],
        ["Cost of Revenues (excl. D&A)"] + [fmt_c(ws_is.cell(8, c).value) for c in t_cols],
        ["Gross Profit (excl. D&A)"] + [fmt_c(ws_is.cell(9, c).value) for c in t_cols],
        ["S&M, R&D & G&A Expenses"] + [fmt_c(sum(float(ws_is.cell(r, c).value) for r in (11,12,13))) for c in t_cols],
        ["Depreciation & Amortization"] + [fmt_c(float(ws_is.cell(14,c).value)+float(ws_is.cell(15,c).value)) for c in t_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_c(ws_is.cell(17, c).value) for c in t_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in t_cols],
        ["GAAP EBITDA (Incl. SBC)"] + [fmt_c(ws_is.cell(19, c).value) for c in t_cols],
        ["Interest Expense & Other, Net"] + [fmt_c(float(ws_is.cell(21,c).value)+float(ws_is.cell(22,c).value)) for c in t_cols],
        ["Income Tax Provision"] + [fmt_c(ws_is.cell(24, c).value) for c in t_cols],
        ["GAAP Net Income"] + [fmt_c(ws_is.cell(26, c).value) for c in t_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(28, c).value:.2f}" for c in t_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_c(ws_is.cell(29, c).value, 2) for c in t_cols],
        ["Non-GAAP Adjusted EPS ($/sh)"] + [fmt_c(ws_is.cell(37, c).value, 2) for c in t_cols],
        ["Memo: Stock-Based Comp ($M)"] + [fmt_c(ws_is.cell(32, c).value) for c in t_cols],
    ]
    add_styled_table(doc, is_hdr, is_rows, col_widths=[2.1, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7], right_align_from=1, highlight_rows=[0, 6, 11, 14], font_size=7.6)

    add_h2(doc, "6.3 Cash Flow Generation, Balance Sheet & Negative Book Equity Analysis")
    add_body(doc,
        "MSCI is an exceptional cash-compounding engine. FY2026E CFO ($1,651.7M) and Free Cash Flow ($1,485.2M, 41.9% FCF margin after $166.5M PP&E and capitalized software) track squarely inside management's reaffirmed FY2026 guidance ($1,485M–$1,545M FCF). As one-time 2026 tax/working capital timing normalizes, FCF expands to $1,795.2M in FY2027E (45.9% margin) and $2,698.8M by FY2031E (48.0% margin) — generating $11.2 billion in cumulative Free Cash Flow over FY2027E–FY2031E.")
    add_body(doc,
        "Balance Sheet & Capital Structure Note: As of September 30, 2026, MSCI reported a GAAP Shareholders' Deficit of ($3,016.4 million). This negative book equity is a hallmark of high-ROIC asset-light capital return rather than distress — driven entirely by $10,958.2 million in cumulative treasury stock repurchases recorded at cost against $6,079.4 million in retained earnings. Gross debt principal stands at $6,760.0 million (3.21x LTM GAAP EBITDA; Fitch BBB- Positive outlook) with $5,950 million in fixed-rate senior notes (3.25%–5.25% coupons), $810 million drawn on the revolving credit facility (due Aug 2030), and zero maturities prior to 2029. In our Base Case, gross debt remains stable while organic FCF funds $1,100M–$1,300M/year in share repurchases and 11% annual dividend growth, naturally de-levering Gross Debt/EBITDA from 3.11x (FY26E) to 1.92x (FY31E) while maintaining cash above management's $225M–$275M minimum operating threshold.")

    add_chart(doc, "chart_12_fcf_and_conversion.png", "Figure 11: Operating Cash Flow, Free Cash Flow ($M) & FCF Margin (%) (FY2022A–FY2031E)")
    add_chart(doc, "chart_13_capital_allocation.png", "Figure 12: Capital Allocation Mix ($M) & Diluted Share Count Contraction (FY2022A–FY2031E)")
    add_chart(doc, "chart_26_debt_maturity_wall.png", "Figure 16: Senior Notes & Revolver Debt Maturity Profile ($6,760M Principal, 2027–2036)")

    # Balance Sheet & Cash Flow Summary Table
    bs_hdr = ["Balance Sheet & Cash Flow ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY29E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_c(ws_bs.cell(6, c).value) for c in t_cols],
        ["Accounts Receivable, Net"] + [fmt_c(ws_bs.cell(7, c).value) for c in t_cols],
        ["Goodwill & Intangibles, Net"] + [fmt_c(float(ws_bs.cell(12,c).value)+float(ws_bs.cell(13,c).value)) for c in t_cols],
        ["Total Assets"] + [fmt_c(ws_bs.cell(15, c).value) for c in t_cols],
        ["Deferred Revenue (Current)"] + [fmt_c(ws_bs.cell(18, c).value) for c in t_cols],
        ["Long-Term Debt (Carrying)"] + [fmt_c(ws_bs.cell(20, c).value) for c in t_cols],
        ["Total Liabilities"] + [fmt_c(ws_bs.cell(24, c).value) for c in t_cols],
        ["Total Shareholders' Equity (Deficit)"] + [fmt_c(ws_bs.cell(30, c).value) for c in t_cols],
        ["Balance Check (Assets - L&E)"] + [fmt_c(ws_bs.cell(32, c).value, 2) for c in t_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_c(ws_cf.cell(14, c).value) for c in t_cols],
        ["Total CapEx & Cap. Software"] + [fmt_c(float(ws_cf.cell(18,c).value)+float(ws_cf.cell(19,c).value)) for c in t_cols],
        ["Free Cash Flow (FCF)"] + [fmt_c(ws_cf.cell(23, c).value) for c in t_cols],
        ["Share Repurchases"] + [fmt_c(ws_cf.cell(27, c).value) for c in t_cols],
        ["Cash Dividends Paid"] + [fmt_c(ws_cf.cell(28, c).value) for c in t_cols],
        ["Gross Debt / GAAP EBITDA"] + [fmt_m(ws_bs.cell(38, c).value) for c in t_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, col_widths=[2.1, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7, 0.7], right_align_from=1, highlight_rows=[3, 7, 11], font_size=7.6)

    # =========================================================================
    # SECTION 7: VALUATION ANALYSIS — WACC, 10-YEAR DCF & PEER COMPS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "7. Valuation Analysis — WACC, 10-Year DCF & Comparable Companies")
    add_h2(doc, "7.1 Gross-Capitalization WACC Build (9.43%)")
    add_body(doc,
        "We derive MSCI's 9.43% WACC using strict gross-capitalization weights (87.18% Market Equity $45,972.1M on 72.123M TSM diluted shares; 12.82% Gross Debt Principal $6,760.0M; 0.0% Preferred), spot November 27, 2026 US 10-year Treasury yield (4.934%), 5-year monthly equity beta (1.15), Damodaran implied US Equity Risk Premium (4.50%, yielding Ke = 10.11%), and pre-tax cost of debt of 6.06% (Rf + 112.5 bps credit spread from MSCI's BBB- Positive 5.25% 2035 Senior Notes; after-tax Kd = 4.79% at 21.0% US statutory tax rate).")

    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury, Nov 27, 2026)", "4.93%", "Equity Market Value (E = 72.12M x $637.41)", "$45,972.1M (87.18%)"],
        ["Levered Equity Beta (5Y Monthly, Finviz)", "1.15", "Gross Debt Principal (D, Note 7 ex-Leases)", "$6,760.0M (12.82%)"],
        ["Implied Equity Risk Premium (ERP) [ASSUMPTION]", "4.50%", "Preferred Equity (P)", "$0.0M (0.00%)"],
        ["Cost of Equity (Ke = Rf + Beta x ERP)", "10.11%", "Total Gross Capitalization (E + D + P)", "$52,732.1M (100.0%)"],
        ["Pre-Tax Cost of Debt (Rf + 112.5 bps BBB- Pos)", "6.06%", "Marginal Tax Rate (Interest Tax Shield)", "21.00%"],
        ["After-Tax Cost of Debt (Kd x (1 - t))", "4.79%", "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", "9.43%"],
    ]
    add_styled_table(doc, ["Cost Component", "Value", "Capital Structure / Tax Component", "Value / Weight"],
                     wacc_rows, col_widths=[2.45, 0.85, 2.45, 1.25], right_align_from=1, highlight_rows=[5], font_size=7.9)

    add_h2(doc, "7.2 Two-Stage 10-Year DCF Bridge & Sensitivity Analysis")
    add_body(doc,
        "To avoid an artificial Year-6 growth cliff for a 9%+ Year-5 compounder, our DCF links Stage 1 (FY2027E–FY2031E) live from the 3-statement model and explicitly tapers Stage 2 (FY2032E–FY2036E) revenue growth from 8.0% down to 5.0% while holding GAAP EBIT margin steady at 57.2%. Explicit UFCFs are mid-year discounted at 9.43% (PV = $17,482.0M). Under Perpetuity Growth (3.25% g, mid-year N-0.5), PV of Terminal Value equals $26,085.5M (59.9% of EV — squarely inside the 50%–70% mature-company benchmark), yielding $513.96/share (implying a conservative 12.7x Yr10 EV/EBITDA). Under Exit Multiple (20.0x Yr10 EBITDA, strict end-of-year N=10.0), PV of Terminal Value equals $39,136.8M (69.1% of EV), yielding $694.92/share (+9.0%). The 50/50 Blended DCF value is $604.44/share (-5.2% vs. $637.41).")

    dcf_br = [
        ["PV of Explicit 10-Year UFCF (FY27E–FY36E)", fmt_c(ws_dcf["C30"].value), fmt_c(ws_dcf["E30"].value), fmt_c(ws_dcf["G30"].value)],
        ["PV of Terminal Value (Perp N-0.5 / Exit N=10)", fmt_c(ws_dcf["C31"].value), fmt_c(ws_dcf["E31"].value), fmt_c(ws_dcf["G31"].value)],
        ["Implied Enterprise Value (EV)", fmt_c(ws_dcf["C32"].value), fmt_c(ws_dcf["E32"].value), fmt_c(ws_dcf["G32"].value)],
        ["  Terminal Value % of EV (50%–70% Benchmark)", fmt_p(ws_dcf["C33"].value), fmt_p(ws_dcf["E33"].value), fmt_p(ws_dcf["G33"].value)],
        ["Less: Gross Debt Principal (Excl. Op. Leases)", fmt_c(ws_dcf["C34"].value), fmt_c(ws_dcf["E34"].value), fmt_c(ws_dcf["G34"].value)],
        ["Plus: Cash & Cash Equivalents (Sep 30, 2026)", fmt_c(ws_dcf["C36"].value), fmt_c(ws_dcf["E36"].value), fmt_c(ws_dcf["G36"].value)],
        ["Implied Equity Value", fmt_c(ws_dcf["C38"].value), fmt_c(ws_dcf["E38"].value), fmt_c(ws_dcf["G38"].value)],
        ["Implied Share Price (72.123M TSM Shares)", fmt_c(ws_dcf["C40"].value, 2), fmt_c(ws_dcf["E40"].value, 2), fmt_c(ws_dcf["G40"].value, 2)],
        ["Implied Return vs. $637.41 Current Price", fmt_p(ws_dcf["C42"].value, 1, True), fmt_p(ws_dcf["E42"].value, 1, True), fmt_p(ws_dcf["G42"].value, 1, True)],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge ($M, except per-share)", "Perpetuity (3.25% g)", "Exit Mult (20.0x)", "50/50 Blended DCF"],
                     dcf_br, col_widths=[2.95, 1.35, 1.35, 1.35], right_align_from=1, highlight_rows=[2, 6, 7], font_size=8.0)

    add_chart(doc, "chart_29_dcf_ev_equity_bridge.png", "Figure 18: 10-Year Blended DCF Enterprise-to-Equity Value Waterfall Bridge ($B)")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 17: 5x5 DCF Valuation Sensitivity Heatmaps (WACC vs. Terminal g & Exit Multiple)")

    add_h2(doc, "7.3 Public Comparable Companies Benchmarking")
    add_body(doc,
        "We compare MSCI against seven US-listed financial data, ratings, and exchange peers using synchronized November 27, 2026 market data. MSCI trades at a justified premium to the peer median (24.9x vs. 17.3x LTM EV/EBITDA; 27.8x vs. 22.9x Forward P/E) because its 61.4% EBITDA margin leads the entire peer group by +950 bps over the median (+310 bps over #2 ICE) alongside top-quartile 12.3% LTM revenue growth. Applying quality-adjusted forward multiples of 22.5x FY2027E EV/EBITDA (a modest +1.3x premium to Moody's 21.2x LTM) and 27.5x FY2027E Adjusted EPS ($22.90) yields implied values of $663.24 (+4.1%) and $629.79 (-1.2%), confirming limited multiple-expansion upside from $637.41.")

    cmp_rows = []
    for r in list(range(6, 13)) + [16, 15, 20]:
        cmp_rows.append([
            str(ws_cmp.cell(r, 1).value),
            str(ws_cmp.cell(r, 2).value),
            fmt_c(ws_cmp.cell(r, 6).value, 0),
            fmt_p(ws_cmp.cell(r, 8).value),
            fmt_p(ws_cmp.cell(r, 10).value),
            fmt_m(ws_cmp.cell(r, 11).value),
            fmt_m(ws_cmp.cell(r, 12).value),
            fmt_m(ws_cmp.cell(r, 13).value),
        ])
    add_styled_table(doc, ["Company", "Ticker", "EV ($M)", "LTM Rev Gr%", "EBITDA M%", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
                     cmp_rows, col_widths=[1.85, 0.55, 0.85, 0.8, 0.8, 0.7, 0.75, 0.7], right_align_from=2, highlight_rows=[7, 9], font_size=7.7)

    add_chart(doc, "chart_31_peer_valuation_multiples.png", "Figure 19: Peer Group Valuation Multiples — LTM EV/EBITDA & Forward P/E")

    add_h2(doc, "7.4 Weighted Price Target Reconciliation & Football Field Summary")
    val_rows = []
    for r in range(6, 11):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_p(ws_val.cell(r, 2).value, 0),
            fmt_c(ws_val.cell(r, 3).value, 2),
            fmt_c(ws_val.cell(r, 4).value, 2),
            fmt_c(ws_val.cell(r, 5).value, 2),
            fmt_c(ws_val.cell(r, 6).value, 2),
            fmt_p(ws_val.cell(r, 7).value, 1, True),
        ])
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Low", "Base / Mid", "High", "Weighted", "Implied Ret."],
                     val_rows, col_widths=[2.55, 0.62, 0.72, 0.78, 0.72, 0.81, 0.80], right_align_from=1, highlight_rows=[4], font_size=7.9)

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20: Valuation Football Field Summary ($/Share; Current $637.41 vs. Target $631.99)")

    # =========================================================================
    # APPENDICES A, B, C
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Historical Quarterly Equity ETF AUM & Operating KPIs")
    kpi_rows = [
        ["Q1 2024", "$1,582.6B", "92.8%", "$2,727M", "2.49 bps*", "Q1 2024 Earnings Release"],
        ["Q2 2024", "$1,631.9B", "94.8%", "$2,786M", "2.47 bps*", "Q2 2024 Earnings Release"],
        ["Q3 2024", "$1,761.8B", "94.2%", "$2,894M", "2.45 bps*", "Q3 2024 Earnings Release"],
        ["Q4 2024", "$1,724.7B", "93.1%", "$2,924M", "2.44 bps",  "FY2024 Earnings Release"],
        ["Q1 2025", "$1,783.1B", "95.3%", "$2,980M", "2.43 bps*", "Q1 2025 Earnings Release"],
        ["Q2 2025", "$2,024.6B", "94.4%", "$3,115M", "2.42 bps*", "Q2 2025 Earnings Release"],
        ["Q3 2025", "$2,211.0B", "94.7%", "$3,187M", "2.41 bps",  "Q3 2025 Earnings Release"],
        ["Q4 2025", "$2,340.7B", "94.4%", "$3,305M", "2.38 bps",  "FY2025 Earnings Release (Jan 28, 2026)"],
        ["Q1 2026", "$2,403.0B", "94.6%", "$3,380M", "2.35 bps*", "Q1 2026 Earnings Release (Apr 21, 2026)"],
        ["Q2 2026", "$2,818.0B", "94.8%", "$3,490M", "2.31 bps*", "Q2 2026 Earnings Release (Jul 2026)"],
        ["Q3 2026", "$2,905.0B", "95.0%", "$3,572M", "2.28 bps",  "Q3 2026 Earnings Release (Oct 20, 2026)"],
    ]
    add_styled_table(doc, ["Quarter", "Linked Equity ETF AUM", "Retention Rate", "Total Run Rate", "Avg ETF Fee", "Primary Source"],
                     kpi_rows, col_widths=[0.85, 1.25, 0.95, 1.0, 0.95, 2.0], right_align_from=1, highlight_rows=[10], font_size=7.8)
    add_body(doc, "*Interim quarterly bps points interpolated between disclosed annual/Q3 periods; all period-end ETF AUM and Q3 2026 Run Rate/Retention figures verified directly from MSCI earnings releases.", space_after=8)

    add_h1(doc, "Appendix B: Primary Data Sources & Verification Log")
    sources = [
        ("MSCI FY2025 Form 10-K (Filed February 6, 2026)", "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001408198&type=10-K", " — Audited FY2023–FY2025 IS, BS, CF, segment/geographic footnotes, Note 10 SBC/options, BlackRock 10.2% concentration."),
        ("MSCI Q3 2026 Form 10-Q (Period Ended September 30, 2026; Filed October 20, 2026)", "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001408198&type=10-Q", " — Q3/9M 2026 financials, Sep 30, 2026 Balance Sheet, Note 4 EPS, Note 5 Acquisitions (Vantager, Compass, PM Insights, First Street), Note 7 Debt."),
        ("MSCI 2026 Definitive Proxy Statement DEF 14A (Filed March 11, 2026)", "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001408198&type=DEF+14A", " — Executive officer bios, Board independence (10 of 11), beneficial insider ownership (3.76% group; 3.08% Fernandez)."),
        ("MSCI Q3 2026 Earnings Release & Call (October 20, 2026)", "https://ir.msci.com/news-releases/news-release-details/msci-reports-financial-results-third-quarter-and-nine-months-11", " — $3,571.9M Run Rate, 95.0% retention, $2,905B linked ETF AUM, FY2026 guidance, Fernandez AI reinvestment commentary."),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001408198)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001408198.json", " — Full GAAP historical cross-verification."),
        ("Finviz & Digrin Live Market / Peer Data (November 27, 2026)", "https://finviz.com/quote.ashx?t=MSCI", " — Synchronized close ($637.41), 52W range, beta (1.15), peer multiples (SPGI, MCO, ICE, NDAQ, VRSK, FDS, MORN), and monthly history."),
        ("Investing.com US 10-Year Treasury Yield (November 27, 2026)", "https://www.investing.com/rates-bonds/u.s.-10-year-bond-yield", " — Spot 10-Year Treasury yield 4.934% used as Risk-Free Rate in WACC build."),
    ]
    for title, url, desc in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_after = Pt(3)
        add_hyperlink(p, url, title)
        r = p.add_run(desc)
        r.font.name, r.font.size, r.font.color.rgb = FONT_NAME, Pt(8.5), C_DARK

    add_h1(doc, "Appendix C: Mandatory Disclosures & Research Integrity Statement")
    add_callout(doc,
        "DRAFT RESEARCH DOCUMENT — INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "1. Draft Status & No Investment Advice: This initiating coverage draft was prepared solely for internal institutional research review and educational modeling purposes. It does not constitute personalized investment advice, an offer to buy or sell any security, or a solicitation of any investment strategy. All outputs require sign-off by a qualified human equity research analyst ([ANALYST NAME — REVIEW REQUIRED]).\n"
        "2. GAAP vs. Non-GAAP Separation: All US GAAP metrics (Operating Income, GAAP EBITDA, GAAP Net Income, GAAP Diluted EPS) are explicitly separated from Non-GAAP measures (Adjusted EBITDA, Adjusted Diluted EPS). Notably, MSCI's Non-GAAP Adjusted EBITDA does not add back stock-based compensation ($111.3M FY25; $126.1M LTM), and our DCF UFCF retains stock-based compensation as a real operating expense.\n"
        "3. Model Verification & Audit Controls: The companion 9-tab workbook (MSCI_Financial_Model_2026-11-28.xlsx) passed automated LibreOffice formula recalculation (1,584 live formulas, 0 formula errors, 0 uncached formulas, 0 What-If data tables) and institutional DCF structural validation (validate_dcf.py: PASS, 0 errors, 0 warnings; exact $0.00 Balance Sheet balance checks and cash tie-outs across all periods FY2022A–FY2031E).\n"
        "4. Conflict of Interest & Timeliness: Prepared as of November 28, 2026 using market close data as of November 27, 2026 and MSCI's most recent Q3 2026 Form 10-Q (filed October 20, 2026). Forward projections represent explicit analyst assumptions subject to macroeconomic, equity-market, and competitive risks.",
        bg=HEX_ALERT, border_col="9C0006")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report to {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")

if __name__ == "__main__":
    build_report()
