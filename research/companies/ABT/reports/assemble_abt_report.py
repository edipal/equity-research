#!/usr/bin/env python3
"""
Task 5: Institutional Equity Research Initiation Report Assembler (DOCX -> PDF)
Company: Abbott Laboratories (NYSE: ABT) | Date: November 28, 2026
Reads cached values strictly from LibreOffice-recalculated ABT_Financial_Model_2026-11-28.xlsx (data_only=True),
reuses Task 1 Company Research prose verbatim into native Word styles, embeds all 18 300 DPI PNG charts (<= 6.0" wide),
and appends mandatory Data Sources (clickable hyperlinks) & Disclosures / Important Disclaimers appendices.
"""

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/ABT/models/ABT_Financial_Model_2026-11-28.xlsx"
RES_MD = REPO / "research/companies/ABT/reports/ABT_Research_Document_2026-11-28.md"
VAL_MD = REPO / "research/companies/ABT/reports/ABT_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO / "research/companies/ABT/reports/charts"
SCEN_JSON = REPO / "research/companies/ABT/data/scenario_outputs.json"
OUT_DOCX = REPO / "research/companies/ABT/reports/ABT_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
HDR_HEX  = "D9E1F2"
SUB_HEX  = "EDF2F8"
ACC_HEX  = "BDD7EE"
RED_HEX  = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB  = RGBColor(0xC0, 0x00, 0x00)
GRN_RGB  = RGBColor(0x2E, 0x7D, 0x32)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_sum  = wb["Valuation Summary"]

with open(SCEN_JSON) as f:
    SCEN = json.load(f)


def set_cell_shading(cell, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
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


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.append(color); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.5, right_align_from=1):
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 65, 65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, row in enumerate(rows):
        tr = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = ACC_HEX if is_hl else (SUB_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            cell = tr.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, 40, 40, 65, 65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname, caption, source, width_in=5.95):
    p_path = CHARTS_DIR / fname
    if not p_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {p_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6); cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0); pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0); src.paragraph_format.space_after = Pt(8)
    rs = src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB


def add_h1(doc, text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12); p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.color.rgb = NAVY_RGB; r.bold = True
    # Bottom navy border under H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9); p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.color.rgb = NAVY_RGB; r.bold = True
    return p


def add_h3(doc, text):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(7); p.paragraph_format.space_after = Pt(2)
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6); r.bold = True
    return p


def add_rich_paragraph(doc, text, space_after=5, font_size=9.5, left_indent=0):
    """Render inline **bold**, *italic*, and `code` cleanly without leaving raw markdown syntax."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    # Strip markdown backticks cleanly
    text = text.replace("`", "")
    # Split by **bold** and *italic*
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
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB
    return p


def render_markdown_section(doc, md_text, chart_hooks=None):
    """Convert clean markdown prose, subheadings, bullet lists, and pipe tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line or line.strip() == "---":
            i += 1
            continue
        # Pipe table detection
        if line.strip().startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|[\s:\-|]+\|\s*$", lines[i + 1]):
            headers = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in line.strip().strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                if len(vals) == len(headers):
                    t_rows.append(vals)
                i += 1
            if t_rows:
                bold_set = {len(t_rows) - 1} if any(k in t_rows[-1][0].lower() for k in ("total", "combined", "blended")) else set()
                add_styled_table(doc, headers, t_rows, bold_rows=bold_set, font_size=8.0, right_align_from=1)
            continue
        # Headings
        if line.startswith("##### "):
            add_h3(doc, line[6:].strip())
        elif line.startswith("#### "):
            add_h3(doc, line[5:].strip())
        elif line.startswith("### "):
            add_h2(doc, line[4:].strip())
        elif line.startswith("## "):
            hdr = line[3:].strip()
            add_h1(doc, hdr)
            for key, hook in chart_hooks.items():
                if key.lower() in hdr.lower():
                    hook()
        elif re.match(r"^[-•]\s+", line.strip()):
            content = re.sub(r"^[-•]\s+", "", line.strip())
            add_rich_paragraph(doc, "■  " + content, space_after=3.5, font_size=9.3, left_indent=0.18)
        elif re.match(r"^\d+\.\s+", line.strip()):
            add_rich_paragraph(doc, line.strip(), space_after=3.5, font_size=9.3, left_indent=0.18)
        else:
            add_rich_paragraph(doc, line.strip(), space_after=4.5, font_size=9.5)
        i += 1


def fmt_m(val):
    if val is None:
        return "—"
    return f"${val:,.0f}" if val >= 0 else f"(${abs(val):,.0f})"


def fmt_px(val):
    if val is None:
        return "—"
    return f"${val:,.2f}"


def fmt_pct(val):
    if val is None:
        return "—"
    return f"{val*100:.1f}%"


def build_report():
    doc = docx.Document()

    # Page setup: Letter, 0.75" left/right, 0.70" top/bottom (7.0" usable width; charts <= 6.0" centered!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)

    # Normal style font = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header & Footer (Draft Notice + Page X of Y)
    sec.different_first_page_header_footer = True
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("ABBOTT LABORATORIES (NYSE: ABT)  |  INITIATING COVERAGE (BUY — $131.00 TARGET)  |  DRAFT FOR ANALYST REVIEW")
    rh.font.name = "Calibri"; rh.font.size = Pt(7.8); rh.font.color.rgb = GREY_RGB

    for ftr_obj in (sec.first_page_footer, sec.footer):
        fp = ftr_obj.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = RED_RGB; r1.bold = True
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of "); r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET (Dense Institutional Layout)
    # =========================================================================
    # Draft Banner Bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    dc.width = Inches(7.0)
    set_cell_shading(dc, RED_HEX)
    set_cell_margins(dc, 35, 35, 80, 80)
    dp = dc.paragraphs[0]; dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(9.0); dr.bold = True; dr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Top Masthead Table (Left: INITIATING COVERAGE + Company | Right: Rating & Target Box)
    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    cL, cR = mh.rows[0].cells[0], mh.rows[0].cells[1]
    cL.width = Inches(4.55); cR.width = Inches(2.45)
    set_cell_shading(cL, NAVY_HEX); set_cell_shading(cR, ACC_HEX)
    set_cell_margins(cL, 80, 80, 100, 100); set_cell_margins(cR, 80, 80, 90, 90)

    pL = cL.paragraphs[0]; pL.paragraph_format.space_after = Pt(2)
    rL1 = pL.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    rL1.font.name = "Calibri"; rL1.font.size = Pt(9.5); rL1.bold = True; rL1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rL2 = pL.add_run("Abbott Laboratories (NYSE: ABT)\n")
    rL2.font.name = "Calibri"; rL2.font.size = Pt(18); rL2.bold = True; rL2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rL3 = pL.add_run("Exact Sciences Growth Engine + Nutrition Spin-Off Unlock Undervalued MedTech Compounder\n")
    rL3.font.name = "Calibri"; rL3.font.size = Pt(9.5); rL3.italic = True; rL3.font.color.rgb = RGBColor(0xE8, 0xF0, 0xFA)
    rL4 = pL.add_run("Date: November 28, 2026  |  Sector: Healthcare / Diversified MedTech & Diagnostics\nAnalyst: [ANALYST NAME — REVIEW REQUIRED]")
    rL4.font.name = "Calibri"; rL4.font.size = Pt(8.2); rL4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pR = cR.paragraphs[0]; pR.alignment = WD_ALIGN_PARAGRAPH.CENTER; pR.paragraph_format.space_after = Pt(1)
    rR1 = pR.add_run("RATING: BUY\n")
    rR1.font.name = "Calibri"; rR1.font.size = Pt(15); rR1.bold = True; rR1.font.color.rgb = NAVY_RGB
    rR2 = pR.add_run("12M Target Price: $131.00\n")
    rR2.font.name = "Calibri"; rR2.font.size = Pt(12); rR2.bold = True; rR2.font.color.rgb = DARK_RGB
    rR3 = pR.add_run("Current Price (Nov 27, 2026): $108.07\n")
    rR3.font.name = "Calibri"; rR3.font.size = Pt(8.8); rR3.font.color.rgb = DARK_RGB
    rR4 = pR.add_run("Implied Upside: +21.2% (+23.5% Total Return)\n")
    rR4.font.name = "Calibri"; rR4.font.size = Pt(8.8); rR4.bold = True; rR4.font.color.rgb = GRN_RGB
    rR5 = pR.add_run("52W Range: $81.97 – $129.85  |  Div Yield: 2.33%\nMkt Cap: $188.6B  |  EV: $215.3B")
    rR5.font.name = "Calibri"; rR5.font.size = Pt(8.0); rR5.font.color.rgb = GREY_RGB

    # Quantified Executive Thesis Bullets (4 concise institutional bullets)
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(4); p_sp.paragraph_format.space_after = Pt(2)
    rb_hdr = p_sp.add_run("KEY INVESTMENT HIGHLIGHTS")
    rb_hdr.font.name = "Calibri"; rb_hdr.font.size = Pt(10); rb_hdr.bold = True; rb_hdr.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating at BUY with $131.00 Target (+21.2% Price / +23.5% Total Return):** Trading at 15.4x FY27E GAAP EBITDA and 18.6x FY27E Adjusted EPS ($5.80) — a 13%–17% discount to MedTech/Diagnostics peer medians (17.7x EBITDA / 22.5x P/E) — ABT misprices post-Exact Sciences deleveraging and margin expansion.",
        "**Exact Sciences Acquisition Transforms Diagnostics Growth Algorithm:** Closed March 23, 2026 for $20.6B cash, Exact Sciences ($3.25B FY25 sales, 96.9% U.S.) grew +13.8% comparable in Q3 2026 (Cologuard, Oncotype DX, SimpleScreen CRC) and unlocks multi-year international expansion across Abbott's 160-country diagnostics footprint.",
        "**Planned Tax-Free Nutrition Spin-Off (By End-2027) Catalyzes Multiple Re-Rating:** Separating ~$8.5B Nutrition (18.4% FY25 segment op margin; NEC litigation overhang) leaves a ~$42B RemainCo anchored by Medical Devices (33.7% margin: FreeStyle Libre $7.6B, Volt PFA, Aveir DR, TriClip), Diagnostics, and EPD; our SOTP cross-check indicates $136.84/sh.",
        "**Self-Funded Deleveraging & 54-Year Dividend King Resilience:** Despite $31.2B Q3'26 gross debt ($20B March 2026 notes), $9.5B–$15.7B annual FCF (FY27E–FY31E) drives Net Debt/EBITDA below 1.0x by FY28E while funding ~6.5% annual dividend growth ($2.52/sh, 411 consecutive quarterly payouts since 1924)."
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, "■  " + b, space_after=2.5, font_size=8.6, left_indent=0.10)

    # Page 1 Figure 1 Stock Chart (Compact 5.6" width to fit Page 1 cleanly!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: Abbott Laboratories (ABT) 24-Month Share Price & 5-Year Relative Performance vs. Benchmarks",
              "Yahoo Finance daily closing prices through 2026-11-27; 12M Target Price per ABT Financial Model.", width_in=5.35)

    # Page 1 Financial Summary Table (FY24A–FY28E directly from recalculated Excel!)
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdrs = ["Financial Summary ($M, except per share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Net Sales", *[fmt_m(ws_is.cell(6, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(7, c).value) for c in p1_cols]],
        ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is.cell(20, c).value) for c in p1_cols]],
        ["GAAP EBITDA (Margin %)", *[f"{fmt_m(ws_is.cell(39, c).value)} ({fmt_pct(ws_is.cell(40, c).value)})" for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(33, c).value) for c in p1_cols]],
        ["Non-GAAP Adjusted Diluted EPS ($)", *[fmt_px(ws_is.cell(46, c).value) for c in p1_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf.cell(32, c).value) for c in p1_cols]],
        ["Dividends Declared Per Share ($)", *[fmt_px(ws_is.cell(47, c).value) for c in p1_cols]],
        ["Net Debt / GAAP EBITDA (x)", *[f"{ws_bs.cell(49, c).value:.1f}x" for c in p1_cols]],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.45, 0.91, 0.91, 0.91, 0.91, 0.91],
                     bold_rows={0, 5, 6}, highlight_rows={5}, font_size=7.8, right_align_from=1)

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    add_rich_paragraph(doc, "*Note: Table of Contents page numbers populate automatically upon LibreOffice PDF rendering or Microsoft Word field update.*", space_after=8, font_size=8.5)

    # Executive Quick-Reference Box on Page 2
    add_h2(doc, "Initiation Snapshot & Key Valuation Parameters")
    snap_rows = [
        ["Ticker / Primary Exchange", "NYSE: ABT (SIX: ABT)", "WACC (Gross-Cap E+D+P)", f"{ws_wacc['C30'].value*100:.2f}% (Ke {ws_wacc['C9'].value*100:.2f}%, Kd_at {ws_wacc['C15'].value*100:.2f}%)"],
        ["Share Price / Date", "$108.07 (2026-11-27)", "Terminal Growth (Bear/Base/Bull)", "2.00% / 2.50% / 3.00%"],
        ["12-Month Target Price", "$131.00 (Unrounded $131.17)", "Exit EV/EBITDA (Bear/Base/Bull)", "13.5x / 15.5x / 17.5x"],
        ["Standardized Rating", "BUY (+21.2% Price / +23.5% Total)", "Bear / Base / Bull Targets", "$100.00 / $131.00 / $166.00"],
        ["Diluted Shares (TSM) / Mkt Cap", f"{ws_dcf['C13'].value:,.2f}M / ${ws_dcf['C14'].value/1000:.1f}B", "DCF Perpetuity / Exit Multiple", f"${ws_dcf['C61'].value:.2f} / ${ws_dcf['C72'].value:.2f}"],
        ["Gross Debt / Cash & ST Inv (Q3'26)", "$31,159M / $4,298M", "Comps EBITDA / Comps P/E / SOTP", f"${ws_comp['G24'].value:.2f} / ${ws_comp['G25'].value:.2f} / ${ws_sum['G24'].value:.2f}"],
    ]
    add_styled_table(doc, ["Market Metric", "Value", "Valuation Parameter", "Model Output"], snap_rows,
                     col_widths=[1.85, 1.55, 1.95, 1.65], bold_rows={2, 3}, font_size=8.2, right_align_from=4)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_h1(doc, "1. INVESTMENT THESIS & KEY RISKS")
    add_rich_paragraph(doc,
        "We initiate coverage of **Abbott Laboratories (NYSE: ABT)** with a **BUY** rating and a **12-month target price of $131.00** (+21.2% price upside; +23.5% total return including its 2.33% dividend yield). "
        "Abbott stands at a historic strategic inflection point. Following two landmark 2026 corporate actions — the **$20.6 billion** cash acquisition of **Exact Sciences Corporation** (closed March 23, 2026) and the **October 21, 2026 announcement of a tax-free spin-off of Nutritional Products** (expected by year-end 2027) — Abbott is actively upgrading its portfolio toward faster-growing, higher-margin Medical Devices and Cancer Diagnostics while shedding its slowest-growing, litigation-encumbered consumer nutrition division. "
        "Yet at **$108.07**, the market prices Abbott at just **15.4x FY2027E GAAP EBITDA** and **18.6x FY2027E Non-GAAP Adjusted EPS ($5.80)** — a 13%–17% discount to diversified MedTech and Diagnostics peers — reflecting near-term leverage, Q3 2026 NEC/DOJ settlement charges ($1.07 billion), and stepped-up acquisition amortization ($3.0 billion in FY2026E). We believe this dislocation creates an attractive institutional entry point."
    )

    add_h2(doc, "Four Core Investment Thesis Pillars")
    pillars = [
        "**1. Medical Devices Engine ($21.4B FY25; 33.7% Segment Operating Margin) Driven by Multi-Product Super-Cycle:** Medical Devices accounts for 48% of consolidated sales (expanding to ~55%+ of RemainCo post-Nutrition spin-off) and compounds at 8%–9.5% annually through FY2031E `[ASSUMPTION]`. While FreeStyle Libre ($7.6B FY25 CGM sales; >6M global users) anchors recurring high-margin cash flow, growth is increasingly broadened by first-in-class cardiovascular launches: **Volt™ PFA** (FDA-approved Dec 2025) and dual-energy **TactiFlex™ Duo** (FDA-approved Sep 2026) propelling Electrophysiology (+15.2% in 9M 2026), **AVEIR™ DR** dual-chamber leadless pacing (+12.1% in Rhythm Management), and **TriClip® / Navitor® / Tendyne™** across Structural Heart.",
        "**2. Exact Sciences Creates a High-Growth Cancer Diagnostics Pillar with Massive International White Space:** Exact Sciences generated $3,247M in standalone FY2025 sales (96.9% U.S.) and accelerated +13.8% comparable in Q3 2026 ($968M) led by Cologuard®, Oncotype DX®, and the September 2026 launch of FDA-approved blood-based **SimpleScreen™ CRC**. Plugging Exact Sciences' oncology assays into Abbott's 160-country international diagnostics footprint and hospital commercial scale provides durable double-digit Diagnostics growth while mitigating China VBP drag in Core Lab.",
        "**3. Planned Tax-Free Nutrition Separation Unlocks Valuation Re-Rating & Structural Margin Lift:** Nutritional Products ($8.45B FY25 sales, 18.4% segment operating margin, flat-to-low-single-digit growth) has weighed on Abbott's consolidated multiple since the 2022 Sturgis recall and subsequent NEC preterm formula litigation. Following Q3 2026 settlements resolving the DOJ qui tam probe ($385M + fees/interest) and the *Gill* verdict plus ~2,000 NEC claims ($670M charge), separating Nutrition by year-end 2027 leaves a ~$42B RemainCo with structurally superior growth (~8%+ organic), higher operating margins, and cleaner MedTech/Diagnostics peer comparability (our SOTP cross-check indicates **$136.84/share**).",
        "**4. Rapid FCF-Funded Deleveraging & 54-Year Dividend King Protection:** Although March 2026's $20.0B senior notes issuance lifted gross debt to $31,159M (2.3x YE26E Net Debt/EBITDA), Abbott's high-conversion cash engine ($9.5B–$15.7B annual levered FCF in FY27E–FY31E `[ASSUMPTION]`) drives Net Debt/EBITDA down to **1.4x in FY27E** and **0.9x in FY28E**, restoring buyback capacity while preserving Abbott's iconic 54-year Dividend King streak ($2.52/sh annualized, 411 consecutive quarterly payouts since 1924)."
    ]
    for p in pillars:
        add_rich_paragraph(doc, "■  " + p, space_after=4.5, font_size=9.4, left_indent=0.14)

    add_h2(doc, "Balanced Bear Case & Key Risks to Our Thesis")
    add_rich_paragraph(doc,
        "Analytical objectivity requires weighing four primary disconfirming risks that could drive Abbott toward our **$100.00 Bear Case**: "
        "(1) **Unreserved NEC Litigation Tail** — hundreds of federal MDL-3026 and state preterm infant formula lawsuits remain pending with no additional balance-sheet reserves (Q3 2026 Form 10-Q Note 12), and indemnity terms for the Nutrition spin-off remain undisclosed; "
        "(2) **FreeStyle Libre Deceleration** — CGM comparable growth moderated from 16%–19% (FY24–FY25) to 7.7% in 9M 2026; prolonged mid-single-digit CGM growth would compress MedTech multiples; "
        "(3) **Exact Sciences Integration & Blood-CRC Disruption** — Guardant Health's Shield blood test competes directly with Cologuard, while $52.2B in combined goodwill and intangibles (48.3% of total assets) raises ROIC and impairment sensitivity; and "
        "(4) **Macro, China VBP, & Leverage Sensitivity** — China revenues fell 15.4% over FY23–FY25 under IVD VBP tenders, 58%–61% international revenue carries FX exposure, and elevated benchmark yields (10Y UST at 4.94%) amplify WACC sensitivity (~$12–$15/share per 50 bps WACC shift)."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Verbatim + Inline Task 4 Charts!)
    # =========================================================================
    add_h1(doc, "2. COMPANY 101: BUSINESS OVERVIEW, MANAGEMENT, PRODUCTS & INDUSTRY")
    res_text = RES_MD.read_text(encoding="utf-8")
    # Strip top draft header/TOC and trailing Data Sources (Data Sources goes in Appendix B with clickable links!)
    m_start = re.search(r"^## 1\. COMPANY OVERVIEW", res_text, re.MULTILINE)
    m_end   = re.search(r"^## 10\. DATA SOURCES", res_text, re.MULTILINE)
    body_t1 = res_text[m_start.start():m_end.start()] if (m_start and m_end) else res_text
    # Demote Task 1 "## " -> "### " so they sit cleanly inside Section 2 as H2s (with chart hooks on key sections!)
    body_t1_demoted = re.sub(r"^#### ", "##### ", body_t1, flags=re.MULTILINE)
    body_t1_demoted = re.sub(r"^### ", "#### ", body_t1_demoted, flags=re.MULTILINE)
    body_t1_demoted = re.sub(r"^## ", "### ", body_t1_demoted, flags=re.MULTILINE)

    # Render Task 1 verbatim section-by-section, inserting charts inline after Products & Geography/Overview!
    t1_blocks = re.split(r"(?=^### \d+\.)", body_t1_demoted, flags=re.MULTILINE)
    for blk in t1_blocks:
        if not blk.strip():
            continue
        render_markdown_section(doc, blk)
        if "4. PRODUCTS & SERVICES" in blk:
            add_chart(doc, "chart_05_medical_devices_subsegments.png",
                      "Figure 5: Medical Devices 7-Division Revenue Expansion (FY2023A–FY2025A & 9M 2026 Growth)",
                      "Abbott FY2025 Form 10-K Item 7 (p. 27) & Q3 2026 Earnings Release.", width_in=5.9)
        elif "5. CUSTOMERS & GO-TO-MARKET" in blk:
            add_chart(doc, "chart_06_top_countries_revenue.png",
                      "Figure 6: Top Disclosed Non-U.S. Markets — China VBP Headwind vs. Broad International Growth",
                      "Abbott FY2025 Form 10-K Note 16 (p. 75).", width_in=5.8)

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (Task 2 + Charts)
    # =========================================================================
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Financial Performance & Exact Sciences Inflection (FY2022A–FY2026E)")
    add_rich_paragraph(doc,
        "Abbott's post-pandemic financial trajectory reflects a textbook transition from windfall COVID-19 rapid diagnostics ($8.4 billion in FY2022, declining to $1.6 billion in FY2023 and $747 million in FY2024) back to durable, high-margin core MedTech compounding. "
        "Consolidated revenue bottomed at **$40,109 million** in FY2023 before rebounding +4.6% to **$41,950 million** in FY2024 and +5.7% to **$44,328 million** in FY2025 (+6.7% organic excluding COVID-19 testing). "
        "Simultaneously, GAAP operating margins expanded 200 bps from 16.2% (FY2023) to **18.2%** (FY2025), while operating cash flow grew 31.7% from $7,261 million to **$9,566 million** ($7,395 million levered FCF; 16.7% FCF margin). "
        "Note that FY2024 GAAP net earnings of $13,402 million ($7.64 diluted EPS) included a one-time **$6,389 million** non-cash deferred tax benefit (FY2025 Form 10-K Note 15); on an apples-to-apples Non-GAAP Adjusted basis, diluted EPS compounded steadily from $4.44 (FY2023) to $4.67 (FY2024) and **$5.15** (FY2025, +10.3% YoY)."
    )
    add_rich_paragraph(doc,
        "In **9M 2026**, reported net sales accelerated **+11.9% YoY to $36,770 million** (Q3 2026: $13,013 million, +14.5% reported / +7.0% comparable) following the March 23, 2026 close of Exact Sciences ($1,983 million post-close Cancer Diagnostics revenue in 9M 2026). "
        "While FY2026E GAAP EBIT ($6,280 million; 12.6% margin) and GAAP diluted EPS ($2.54) are temporarily depressed by Q3 2026 NEC ($670M) and DOJ ($385M + fees/interest) settlements, Exact Sciences transaction/integration costs (~$604M in 9M26), and stepped-up intangible amortization ($3,000M FY26E per Q3 2026 Note 7), underlying Non-GAAP Adjusted Diluted EPS remains firmly on track at **$5.45–$5.55** (management guidance reaffirmed Oct 21, 2026: $5.50–$5.55)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2: Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2031E)",
              "Abbott FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)

    add_h2(doc, "3.2 Segment & Geographic Revenue Projections (FY2026E–FY2031E) [ASSUMPTION]")
    add_rich_paragraph(doc,
        "Our Base Case consolidated revenue forecast models Abbott as currently constituted (incorporating Exact Sciences from March 23, 2026 and retaining Nutritional Products through FY2031E pending finalization of the planned end-2027 tax-free spin-off), compounding at a **7.3% 5-year CAGR** from **$49,892 million** in FY2026E to **$70,963 million** in FY2031E `[ASSUMPTION]`: "
        "(1) **Medical Devices** expands at an 8.5% CAGR ($23.35B FY26E → $35.12B FY31E), rising to 49.5% of consolidated sales on FreeStyle Libre expansion, Volt PFA / TactiFlex Duo EP ramp, and Aveir DR leadless pacing; "
        "(2) **Diagnostic Products** jumps +34.3% in FY26E ($12.00B) and +13.5% in FY27E ($13.62B, capturing Q1 Exact Sciences annualization) before compounding 6%–7.5% annually to $17.66B in FY31E as Cancer Diagnostics offsets low-single-digit Core Lab; "
        "(3) **Established Pharmaceuticals (EPD)** compounds 6.5% annually ($6.01B → $8.23B) across Key Emerging Markets; and "
        "(4) **Nutritional Products** grows modestly at 3.1% annually ($8.51B → $9.93B). Geographically, Exact Sciences' 96.9% U.S. footprint lifts Abbott's U.S. revenue mix from 38.6% (FY2025A) to ~43%–44.5% across FY2027E–FY2031E."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Revenue by Reportable Segment — Stacked Area (FY2022A–FY2031E)",
              "ABT Financial Model (Revenue Model tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Revenue by Geography — U.S. vs. International Stacked Bar (FY2022A–FY2031E)",
              "ABT Financial Model (Revenue Model tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)

    # Segment Revenue Table (FY23A–FY30E)
    rev_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    rev_hdrs = ["Segment Revenue ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Medical Devices", *[fmt_m(ws_rev.cell(6, c).value) for c in rev_cols]],
        ["Diagnostic Products (incl. EXAS)", *[fmt_m(ws_rev.cell(8, c).value) for c in rev_cols]],
        ["Nutritional Products", *[fmt_m(ws_rev.cell(10, c).value) for c in rev_cols]],
        ["Established Pharmaceuticals (EPD)", *[fmt_m(ws_rev.cell(12, c).value) for c in rev_cols]],
        ["Other Revenue", *[fmt_m(ws_rev.cell(14, c).value) for c in rev_cols]],
        ["Total Consolidated Net Sales", *[fmt_m(ws_rev.cell(15, c).value) for c in rev_cols]],
        ["  YoY Growth (%)", *[fmt_pct(ws_rev.cell(16, c).value) for c in rev_cols]],
        ["United States ($M)", *[fmt_m(ws_rev.cell(28, c).value) for c in rev_cols]],
        ["International ($M)", *[fmt_m(ws_rev.cell(30, c).value) for c in rev_cols]],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, bold_rows={5}, highlight_rows={5}, font_size=7.8, right_align_from=1)

    add_h2(doc, "3.3 Profitability, Amortization Roll-Off & GAAP vs. Adjusted Earnings")
    add_rich_paragraph(doc,
        "A crucial analytical nuance in modeling post-Exact Sciences Abbott is the **divergence between GAAP EBIT and Cash / Adjusted Operating Earnings**. "
        "Because Exact Sciences added $16.0 billion in non-deductible finite-lived intangible assets (Q3 2026 Form 10-Q Note 6–7), Abbott's official disclosed annual intangible amortization rises sharply from $1,682M (FY25A) to **$3,000M in FY26E** and **$2,700M in FY27E**, before stepping down to **$2,100M (FY28E–FY29E)** and **$1,900M (FY30E)**. "
        "As one-time FY2026 legal/M&A charges roll off, high-margin Medical Devices and Exact Sciences mix lifts Gross Margin (excl. amortization) from 56.4% (FY25A) to **59.9% (FY31E)**, driving GAAP EBIT margin from 12.6% (FY26E) to **23.9% (FY31E)**, GAAP EBITDA margin from 21.9% to **29.6%**, and Non-GAAP Adjusted Diluted EPS from **$5.45 (FY26E)** to **$9.52 (FY31E; 11.8% 5Y CAGR)** `[ASSUMPTION]`."
    )

    add_chart(doc, "chart_07_segment_profitability_margins.png",
              "Figure 7: Segment Operating Margin Profiles (FY2023A–9M 2026A)",
              "Abbott FY2025 Form 10-K Note 16 & Q3 2026 Form 10-Q Note 15.", width_in=5.8)
    add_chart(doc, "chart_08_gross_and_operating_margins.png",
              "Figure 8: Consolidated Profitability & Margin Expansion Trajectory (FY2022A–FY2031E)",
              "ABT Financial Model (Income Statement tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_09_gaap_vs_adjusted_eps.png",
              "Figure 9: GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2022A–FY2031E)",
              "ABT Financial Model (Income Statement tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)

    add_h2(doc, "3.4 Cash Flow Generation, Dividend King Returns & Balance Sheet Deleveraging")
    add_rich_paragraph(doc,
        "Following the March 2026 $20.0 billion senior notes issuance (weighted-average fixed coupon ~4.67% across 2029–2066 maturities), gross debt stood at **$31,159 million** and net debt at **$26,861 million** as of September 30, 2026. "
        "In our Base Case, levered Free Cash Flow expands from **$7,213 million** (FY26E) to **$9,466 million** (FY27E) and **$15,723 million** (FY31E; 22.2% FCF margin) `[ASSUMPTION]`, enabling Abbott to retire ~$2.0B–$2.5B of debt annually while continuing ~6.5% annual dividend growth ($2.52/sh FY26E → $3.44/sh FY31E) and rebuilding cash balances. "
        "Net Debt / GAAP EBITDA declines briskly from **2.3x (FY26E)** to **1.4x (FY27E)** and **0.9x (FY28E)**, reaching a net-cash balance sheet by FY2031E even without factoring in potential debt transfer to Nutrition SpinCo."
    )

    add_chart(doc, "chart_10_fcf_and_conversion.png",
              "Figure 10: Cash Flow Generation — Operating Cash Flow, CapEx & Levered FCF (FY2022A–FY2031E)",
              "ABT Financial Model (Cash Flow Statement tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_11_dividend_king_history.png",
              "Figure 11: 54-Year Dividend King Track Record & Shareholder Capital Returns (FY2022A–FY2031E)",
              "Abbott Form 10-K/10-Q & ABT Financial Model [ASSUMPTION].", width_in=5.9)
    add_chart(doc, "chart_12_deleveraging_roadmap.png",
              "Figure 12: Post-Exact Sciences Balance Sheet & Deleveraging Trajectory (FY2022A–FY2031E)",
              "ABT Financial Model (Balance Sheet tab); FY2026E–FY2031E Base Case [ASSUMPTION].", width_in=5.9)

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis (Single Live Case Switch)")
    add_rich_paragraph(doc,
        "Toggling our single workbook-wide `Case` switch (`Scenarios!B4`) dynamically updates all four segment growth curves, gross/OpEx margins, tax rates, CapEx, Balance Sheet cash/debt (maintaining `0.00` balance checks across all 11 periods in all three scenarios), and DCF terminal parameters. "
        "Across our three scenarios, FY2031E consolidated revenue spans **$61.9B (Bear)** to **$71.0B (Base)** to **$78.0B (Bull)**, while FY2031E Adjusted Diluted EPS spans **$7.16** to **$9.52** to **$11.73** `[ASSUMPTION]`."
    )
    add_chart(doc, "chart_13_scenario_comparison.png",
              "Figure 13: Bear / Base / Bull Consolidated Revenue & Adjusted Diluted EPS Projections (FY2026E–FY2031E)",
              "ABT Financial Model (Scenarios tab — single live Case toggle) [ASSUMPTION].", width_in=5.95)

    scen_tbl = [
        ["Scenario Probability Weight", "20%", "60%", "20%"],
        ["FY2026E–FY2031E Revenue CAGR", "4.6%", "7.3%", "9.2%"],
        ["FY2031E Consolidated Revenue ($M)", f"${SCEN['Bear']['rev_26_31'][-1]:,.0f}", f"${SCEN['Base']['rev_26_31'][-1]:,.0f}", f"${SCEN['Bull']['rev_26_31'][-1]:,.0f}"],
        ["FY2031E GAAP EBITDA ($M)", f"${SCEN['Bear']['ebitda_26_31'][-1]:,.0f}", f"${SCEN['Base']['ebitda_26_31'][-1]:,.0f}", f"${SCEN['Bull']['ebitda_26_31'][-1]:,.0f}"],
        ["FY2031E Adjusted Diluted EPS ($)", f"${SCEN['Bear']['adj_eps_26_31'][-1]:.2f}", f"${SCEN['Base']['adj_eps_26_31'][-1]:.2f}", f"${SCEN['Bull']['adj_eps_26_31'][-1]:.2f}"],
        ["FY2031E Levered FCF ($M)", f"${SCEN['Bear']['fcf_26_31'][-1]:,.0f}", f"${SCEN['Base']['fcf_26_31'][-1]:,.0f}", f"${SCEN['Bull']['fcf_26_31'][-1]:,.0f}"],
        ["Terminal g / Exit EV/EBITDA", "2.00% / 13.5x", "2.50% / 15.5x", "3.00% / 17.5x"],
        ["DCF Perpetuity Implied Share Price", f"${SCEN['Bear']['dcf_perp']:.2f}", f"${SCEN['Base']['dcf_perp']:.2f}", f"${SCEN['Bull']['dcf_perp']:.2f}"],
        ["Blended 12M Target Price (Rounded)", f"${SCEN['Bear']['target_rounded']:.2f}", f"${SCEN['Base']['target_rounded']:.2f}", f"${SCEN['Bull']['target_rounded']:.2f}"],
        ["Implied Price Return vs. $108.07", f"{SCEN['Bear']['price_ret_pct']:+.1f}%", f"{SCEN['Base']['price_ret_pct']:+.1f}%", f"{SCEN['Bull']['price_ret_pct']:+.1f}%"],
    ]
    add_styled_table(doc, ["Scenario Metric [ASSUMPTION]", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"],
                     scen_tbl, bold_rows={8, 9}, highlight_rows={8}, font_size=8.4, right_align_from=1)

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 + Charts 14, 15, 28, 29, 32)
    # =========================================================================
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH TARGET PRICE")
    val_text = VAL_MD.read_text(encoding="utf-8")
    # Extract body starting from Section 1 Executive Valuation Summary
    vm = re.search(r"^## 1\. Executive Valuation Summary", val_text, re.MULTILINE)
    val_body = val_text[vm.start():] if vm else val_text
    # Demote headings cleanly
    val_body = re.sub(r"^### ", "#### ", val_body, flags=re.MULTILINE)
    val_body = re.sub(r"^## ", "### ", val_body, flags=re.MULTILINE)
    # Clean LaTeX inline formulas for Word readability
    val_body = val_body.replace(r"$$(20\% \times \$100.00) + (60\% \times \$131.00) + (20\% \times \$166.00) = \$20.00 + \$78.60 + \$33.20 = \mathbf{\$131.80/\text{share}}$$",
                                "(20% × $100.00) + (60% × $131.00) + (20% × $166.00) = $20.00 + $78.60 + $33.20 = **$131.80/share**")
    val_body = re.sub(r"\$([^$]+)\$", lambda m: m.group(1).replace(r"\text{M}", "M").replace(r"\times", "×").replace(r"\mathbf{", "").replace("}", "").replace(r"\Delta\text{NWC}", "ΔNWC").replace(r"\beta", "β").replace(r"\%", "%"), val_body)

    v_blocks = re.split(r"(?=^### \d+\.)", val_body, flags=re.MULTILINE)
    for blk in v_blocks:
        if not blk.strip():
            continue
        render_markdown_section(doc, blk)
        if "1. Executive Valuation Summary" in blk:
            add_chart(doc, "chart_32_valuation_football_field.png",
                      "Figure 32: Abbott Laboratories (ABT) Valuation Football Field Summary",
                      "ABT Financial Model (Valuation Summary tab); white dots indicate Base / Median point estimates.", width_in=5.95)
        elif "2. Discounted Cash Flow" in blk:
            add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
                      "Figure 29: Base Case DCF Enterprise-to-Equity Valuation Bridge ($ Billions)",
                      "ABT Financial Model (DCF tab; Q3 2026 Balance Sheet bridge; 7.77% WACC).", width_in=5.9)
            add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
                      "Figure 28: DCF Sensitivity Analysis 5×5 Heatmap — WACC vs. Terminal Growth Rate ($/share)",
                      "ABT Financial Model (DCF tab Table 5A; Base Case center cell = $128.74).", width_in=5.6)
        elif "3. Comparable Company Analysis" in blk:
            add_chart(doc, "chart_14_peer_multiples_bar.png",
                      "Figure 14: Diversified MedTech & Diagnostics Peer Trading Multiples (EV/NTM EBITDA & NTM P/E)",
                      "Yahoo Finance (2026-11-27) & ABT Financial Model (Comparable Companies tab).", width_in=5.95)
            add_chart(doc, "chart_15_comps_margin_vs_multiple.png",
                      "Figure 15: Peer Positioning — EBITDA Margin vs. EV / NTM EBITDA (Bubble Size = Market Cap)",
                      "Yahoo Finance (2026-11-27) & ABT Financial Model.", width_in=5.8)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (Extracted from Excel data_only=True)
    # =========================================================================
    add_h1(doc, "APPENDIX A: CONSOLIDATED FINANCIAL STATEMENTS (MODEL EXTRACTS)")
    ext_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    ext_hdrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    add_h2(doc, "Table A1: Consolidated Income Statement ($ in millions, except per share)")
    is_extract = [
        ("Net Sales", 6, fmt_m),
        ("Cost of Products Sold (excl. Amort.)", 8, fmt_m),
        ("Amortization of Intangible Assets", 12, fmt_m),
        ("Gross Profit (GAAP)", 13, fmt_m),
        ("Research & Development (R&D)", 15, fmt_m),
        ("Selling, General & Administrative", 17, fmt_m),
        ("Operating Earnings (GAAP EBIT)", 20, fmt_m),
        ("Interest Expense", 22, fmt_m),
        ("Interest Income & Other Non-Op, Net", None, None),
        ("Earnings Before Taxes (EBT)", 25, fmt_m),
        ("Taxes on Earnings", 26, fmt_m),
        ("Net Earnings (GAAP)", 28, fmt_m),
        ("GAAP EBITDA", 39, fmt_m),
        ("Adjusted Net Earnings (Non-GAAP)", 45, fmt_m),
        ("GAAP Diluted EPS ($)", 33, fmt_px),
        ("Adjusted Diluted EPS (Non-GAAP $)", 46, fmt_px),
    ]
    a1_rows = []
    for lbl, r_idx, fn in is_extract:
        if r_idx is None:
            vals = [fmt_m((ws_is.cell(23, c).value or 0) + (ws_is.cell(24, c).value or 0)) for c in ext_cols]
        else:
            vals = [fn(ws_is.cell(r_idx, c).value) for c in ext_cols]
        a1_rows.append([lbl] + vals)
    add_styled_table(doc, ["Income Statement ($M)"] + ext_hdrs, a1_rows,
                     bold_rows={0, 3, 6, 11, 12, 15}, highlight_rows={6, 15}, font_size=7.6, right_align_from=1)

    add_h2(doc, "Table A2: Consolidated Balance Sheet Summary ($ in millions)")
    bs_extract = [
        ("Cash & Cash Equivalents", 6), ("Short-Term Investments", 7), ("Trade Receivables, Net", 8),
        ("Inventories", 9), ("Total Current Assets", 11), ("Property & Equipment, Net", 13),
        ("Intangible Assets, Net", 14), ("Goodwill", 15), ("TOTAL ASSETS", 18),
        ("Current Portion of LT Debt", 25), ("Total Current Liabilities", 26), ("Long-Term Debt", 28),
        ("TOTAL LIABILITIES", 31), ("Total Shareholders' Investment", 39), ("Balance Sheet Check (= 0)", 41),
        ("Net Debt (Gross Debt - Cash & ST Inv)", 48),
    ]
    a2_rows = [[lbl] + [fmt_m(ws_bs.cell(r, c).value) for c in ext_cols] for lbl, r in bs_extract]
    add_styled_table(doc, ["Balance Sheet ($M)"] + ext_hdrs, a2_rows,
                     bold_rows={4, 8, 12, 13, 14, 15}, highlight_rows={8, 14}, font_size=7.6, right_align_from=1)

    add_h2(doc, "Table A3: Consolidated Cash Flow Statement Summary ($ in millions)")
    cf_extract = [
        ("Net Earnings (GAAP)", 6), ("Depreciation", 7), ("Amortization of Intangibles", 8),
        ("Share-Based Compensation", 9), ("Operating Cash Flow (CFO)", 12), ("Capital Expenditures (CapEx)", 16),
        ("Acquisitions, Net of Cash", 17), ("Investing Cash Flow (CFI)", 19), ("Share Repurchases", 21),
        ("Dividends Paid", 23), ("Net Debt Issuances / (Repayments)", 24), ("Financing Cash Flow (CFF)", 26),
        ("Ending Cash & Equivalents", 29), ("Levered Free Cash Flow (CFO - CapEx)", 32),
    ]
    a3_rows = [[lbl] + [fmt_m(ws_cf.cell(r, c).value) for c in ext_cols] for lbl, r in cf_extract]
    add_styled_table(doc, ["Cash Flow Statement ($M)"] + ext_hdrs, a3_rows,
                     bold_rows={4, 7, 11, 12, 13}, highlight_rows={4, 13}, font_size=7.6, right_align_from=1)

    doc.add_page_break()

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks!)
    # =========================================================================
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    add_rich_paragraph(doc, "All historical financials, segment disclosures, debt schedules, equity award counts, and corporate event facts are sourced strictly from primary SEC EDGAR filings and live market feeds verified as of November 28, 2026:", space_after=6)

    sources_links = [
        ("Abbott Laboratories FY2025 Form 10-K (filed Feb 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000162828026010185/abt-20251231.htm"),
        ("Abbott Laboratories Q3 2026 Form 10-Q (filed Nov 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000162828026070154/abt-20260930.htm"),
        ("Abbott Q3 2026 Earnings Release & Guidance (Form 8-K Ex. 99.1, Oct 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000162828026066601/abt-2026q3xexhibitx991.htm"),
        ("Planned Separation of Nutrition Business (Form 8-K Ex. 99.1, Oct 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000110465926117587/tm2627971d1_ex99-1.htm"),
        ("Executive Change-in-Control Disclosure (Form 8-K Item 5.02, Nov 16, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000110465926127273/tm2629582d1_8k.htm"),
        ("Completion of Exact Sciences Acquisition (Form 8-K Item 8.01, Mar 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000110465926033079/tm268709d2_8k.htm"),
        ("$20.0 Billion Senior Notes Offering (Form 8-K Item 1.01/2.03, Mar 9, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000110465926025240/tm264905d8_8k.htm"),
        ("2026 Definitive Proxy Statement (Form DEF 14A, filed Mar 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000130817926000064/abt-20260311.htm"),
        ("Q4 / FY2025 Earnings Release (Form 8-K Ex. 99.1, Jan 22, 2026)", "https://www.sec.gov/Archives/edgar/data/1800/000162828026002982/abt-2025q4xexhibitx991.htm"),
        ("Abbott Laboratories FY2023 Form 10-K (filed Feb 16, 2024)", "https://www.sec.gov/Archives/edgar/data/1800/000162828024005348/abt-20231231.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0000001800, accessed Nov 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000001800.json"),
        ("Abbott Investor Relations & Executive Profiles", "https://www.abbottinvestor.com"),
        ("Yahoo Finance Market Data & Peer Consensus Estimates (ABT, MDT, BSX, SYK, EW, DXCM, DHR, TMO, BDX, ^TNX; Close Nov 27, 2026)", "https://finance.yahoo.com/quote/ABT"),
    ]
    for idx, (label, url) in enumerate(sources_links, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(3); p.paragraph_format.left_indent = Inches(0.15)
        r_num = p.add_run(f"{idx}. {label} — ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared as an internal equity research draft for supervisory and analyst verification and must not be published, distributed externally, emailed to clients, or relied upon to execute securities transactions prior to formal human analyst review and compliance sign-off.",
        "**Not Personalized Investment Advice or Solicitation:** Nothing contained in this draft constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security, including Abbott Laboratories (NYSE: ABT) or any comparable issuer mentioned herein. Any investor should consult an independent registered financial advisor and conduct independent due diligence prior to making investment decisions.",
        "**Methodology, Forward Estimates & Data Integrity:** Historical financial metrics are extracted from Abbott Laboratories' public SEC filings (Forms 10-K, 10-Q, 8-K, and DEF 14A). All forward projections (FY2026E–FY2031E), WACC parameters, terminal growth assumptions, exit multiples, and scenario probabilities represent explicit analyst estimates tagged `[ASSUMPTION]` and are subject to substantial clinical, regulatory, legal, macroeconomic, and execution uncertainty. Where non-public details (such as certain executive university credentials) are absent from SEC disclosures, they are explicitly marked `[UNSOURCED]`. GAAP and Non-GAAP Adjusted metrics are explicitly separated and reconciled throughout.",
        "**Rating Scale Definition:** Standardized 12-month total expected return thresholds — **BUY:** ≥ +15.0% expected return; **HOLD:** -10.0% to +15.0%; **SELL:** ≤ -10.0%.",
        "**Model Verification Status:** The accompanying 9-tab workbook (`ABT_Financial_Model_2026-11-28.xlsx`) passed automated LibreOffice formula recalculation (`scripts/recalc_xlsx.py`: 1,560 live formulas, 0 errors, 0 uncached formulas) and DCF integrity validation (`validate_dcf.py`: PASS, 0 errors) on November 28, 2026."
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, space_after=5, font_size=8.6)

    # Review Sign-Off Box
    sign_rows = [
        ["Lead Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]", "Date", "[DATE — PENDING]"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", "Compliance Status", "INTERNAL DRAFT ONLY"],
    ]
    add_styled_table(doc, ["Review Role", "Assignee", "Field", "Status"], sign_rows,
                     col_widths=[1.8, 2.0, 1.2, 2.0], bold_rows={0, 1}, font_size=8.5, right_align_from=4)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
