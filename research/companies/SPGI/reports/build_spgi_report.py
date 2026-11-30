#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage Report Assembler for S&P Global Inc. (NYSE: SPGI)
Builds research/companies/SPGI/reports/SPGI_Initiation_Report_2026-11-28.docx
programmatically via python-docx + openpyxl (data_only=True on audited workbook).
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

MODEL_PATH = Path("research/companies/SPGI/models/SPGI_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/SPGI/reports/SPGI_Research_Document_2026-11-28.md")
VAL_MD = Path("research/companies/SPGI/reports/SPGI_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/SPGI/reports/charts")
OUT_DOCX = Path("research/companies/SPGI/reports/SPGI_Initiation_Report_2026-11-28.docx")

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "9C0006"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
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
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_styled_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Convert inline markdown (**bold**, *italic*, `code`) into native Word runs with zero raw tokens."""
    # Remove backticks cleanly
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


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text, marker="■ ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.1
    rm = p.add_run(marker)
    rm.font.name = "Calibri"
    rm.font.size = Pt(size)
    rm.font.bold = True
    rm.font.color.rgb = NAVY_RGB
    add_styled_runs(p, text, base_size=size)
    return p


def add_table(doc, headers, rows, bold_rows=None, highlight_rows=None, font_size=8.2, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rvals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = MBLUE_HEX if is_hl else (GREY_HEX if i % 2 == 1 else None)
        for j, v in enumerate(rvals):
            cell = row_obj.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(v))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    return tbl


def add_chart(doc, fname, caption, source, width_in=5.85):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def render_md_section(doc, md_text, skip_headers=None, chart_hooks=None):
    """Parse structured markdown text cleanly into native Word headings, bullets, tables, and prose."""
    skip_headers = skip_headers or set()
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            if title in skip_headers:
                # Skip until next ## header
                i += 1
                while i < len(lines) and not lines[i].strip().startswith("## "):
                    i += 1
                continue
            add_h2(doc, title)
            if title in chart_hooks:
                for fn, cap, src in chart_hooks[title]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        if line.startswith("### "):
            add_h3(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            brows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in rc for rc in raw_cells):
                    brows.append(len(trows))
                trows.append([rc.replace("**", "").replace("`", "").replace("*", "") for rc in raw_cells])
                i += 1
            add_table(doc, hdrs, trows, bold_rows=brows, font_size=8.0)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), marker="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), marker=f"{m_num.group(1)}. ")
            i += 1
            continue
        add_body(doc, line)
        i += 1


def fm_curr(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fm_eps(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fm_pct(v):
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fm_mult(v):
    if v is None:
        return "—"
    return f"{float(v):.1f}x"


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_exec = wb["Executive Summary"]
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comps & SOTP"]

    doc = docx.Document()
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("S&P Global Inc. (NYSE: SPGI) | INITIATING COVERAGE — DRAFT FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = GREY_RGB

        # Running footer with dynamic PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Prominent Draft Compliance Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = btbl.rows[0].cells[0]
    shade_cell(bc, "FCE4D6")
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead Banner
    mtbl = doc.add_table(rows=1, cols=2)
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mc0, mc1 = mtbl.rows[0].cells[0], mtbl.rows[0].cells[1]
    shade_cell(mc0, NAVY_HEX)
    shade_cell(mc1, NAVY_HEX)
    set_cell_margins(mc0, top=80, bottom=80, left=100, right=60)
    set_cell_margins(mc1, top=80, bottom=80, left=60, right=100)
    p0 = mc0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r_ic = p0.add_run("INITIATING COVERAGE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(9.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = p0.add_run("S&P Global Inc. (NYSE: SPGI)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(17); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB
    p0b = mc0.add_paragraph()
    p0b.paragraph_format.space_after = Pt(0)
    r_sub = p0b.add_run("Post-Mobility Pure-Play Benchmark Franchise Balanced by 4.94% Rates & CapIQ Review")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.2); r_sub.font.italic = True; r_sub.font.color.rgb = WHITE_RGB

    p1 = mc1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    rating_str = str(ws_exec["B5"].value)
    curr_px = float(ws_exec["B6"].value)
    tgt_px = float(ws_exec["B7"].value)
    upside = float(ws_exec["B8"].value) * 100
    r_rat = p1.add_run(f"RATING: {rating_str}\n")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(14); r_rat.font.bold = True; r_rat.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_pt = p1.add_run(f"12M Price Target: ${tgt_px:.2f} ({upside:+.1f}%)\nCurrent Price: ${curr_px:.2f} (2026-11-27)")
    r_pt.font.name = "Calibri"; r_pt.font.size = Pt(9.2); r_pt.font.color.rgb = WHITE_RGB

    # Key Snapshot Strip
    snap_hdrs = ["Market Cap", "Enterprise Value", "52W Range", "FY27E EV/EBITDA", "FY27E Adj P/E", "Div Yield", "Bear / Bull PT", "Analyst Review"]
    snap_vals = [[
        f"${float(ws_dcf['B16'].value)/1000:.1f}B",
        f"${float(ws_dcf['B22'].value)/1000:.1f}B",
        "$361.03–$522.47",
        f"{float(ws_cp['M20'].value):.1f}x",
        f"{float(ws_cp['N20'].value):.1f}x",
        "0.84% ($3.88)",
        "$375.21 / $545.42",
        "[ANALYST NAME — REVIEW REQUIRED]"
    ]]
    add_table(doc, snap_hdrs, snap_vals, bold_rows=[0], font_size=7.6)

    # Page 1 Executive Bullets (4 Quantified Bullets)
    add_bullet(doc, "**Initiate at HOLD with a $473.11 Blended 12-Month Target Price (+2.6% Price Upside; +3.4% Total Return):** Following the July 1, 2026 tax-free spin-off of Mobility Global (NYSE: MBGL), S&P Global is a cleaner, higher-margin benchmark oligopoly across Ratings, S&P Dow Jones Indices, Energy (Platts/CERA), and Market Intelligence. Yet at 17.6x FY27E EV/EBITDA and 23.0x FY27E Adjusted P/E ($20.01/sh), valuation appears balanced between elite franchise compounding and late-2026 rate/portfolio overhangs.", size=8.1)
    add_bullet(doc, "**Elevated 4.94% 10-Year Treasury Compresses Intrinsic Perpetuity DCF ($377.65/sh) vs. Relative Value ($512–$518/sh):** Spot CAPM WACC stands at 9.13% (Rf 4.94%, Beta 1.033, ERP 4.50%, Pre-Tax Kd 5.79% directly from SPGI's Nov 18, 2026 $2.0B Senior Notes offering). While Exit-Multiple DCF ($511.60 at 19.5x FY30E EBITDA), NTM EV/EBITDA Comps ($512.66), and SOTP ($517.90, deducting $11.26B for CME's 27% Indices NCI) imply +11%–12% upside, Perpetuity DCF ($377.65 at g=3.00%) underscores sensitivity to higher-for-longer yields.", size=8.1)
    add_bullet(doc, "**$6.08T U.S. Corporate Maturity Wall & Secular Passive Growth Power 7.2% 5-Year Revenue CAGR & 11.5% UFCF CAGR:** Continuing-operations revenue rose +9.5% YoY in 9M 2026 ($11,074M; 77.8% over-time recurring) with 53.6% Adjusted Operating Margin, prompting raised FY26 guidance (7.4%–8.4% revenue growth, $17.70–$17.95 Adj. EPS vs. our $14,708M / $17.87 Base Case). Over $7.0B in FY26 share repurchases shrink diluted shares ~4–5%/yr while maintaining Net Debt/EBITDA at ~1.4x–1.6x.", size=8.1)
    add_bullet(doc, "**October 27, 2026 Capital IQ Strategic Review Creates Binary Optionality:** Exploring strategic options for Capital IQ and associated data businesses reflects proactive stewardship amid generative-AI desktop seat pressure (FactSet at 14.9x Fwd P/E) while pivoting capital toward proprietary AI feeds (Kensho, Visible Alpha) and private markets ($1.8B With Intelligence). We await rate relief, CapIQ execution clarity, or a ~$410–$420 entry point to turn constructive.", size=8.1)

    # Page 1 Figure 1 Stock Chart (Compact to fit cleanly on Page 1 with full summary table!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — S&P Global (SPGI) 2-Year Share Price Performance vs. S&P 500 & Key Corporate Events", "Yahoo Finance closing prices through 2026-11-27; SEC Form 8-K filings.", width_in=4.55)

    # Page 1 Financial Summary Table (FY23A–FY28E)
    p1_hdrs = ["Continuing Ops ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_cf = [2, 3, 4, 7, 8, 9]
    p1_rows = [
        ["Revenue ($M)"] + [fm_curr(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + ["—"] + [fm_pct(ws_is.cell(7, c).value) for c in p1_cols[1:]],
        ["Recurring GAAP EBITDA ($M)"] + [fm_curr(ws_is.cell(19, c).value) for c in p1_cols],
        ["Non-GAAP Adj. Operating Margin (%)"] + [fm_pct(ws_is.cell(37, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fm_eps(ws_is.cell(30, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fm_eps(ws_is.cell(40, c).value) for c in p1_cols],
        ["FCF Attributable to SPGI ($M)"] + [fm_curr(ws_cf.cell(37, c).value) for c in p1_cf],
    ]
    add_table(doc, p1_hdrs, p1_rows, bold_rows=[0, 2, 5, 6], highlight_rows=[5], font_size=7.8,
              source_note="SPGI Oct 23, 2026 Form 8-K, Q3 2026 Form 10-Q, SPGI Financial Model [ASSUMPTION]. Excludes Mobility Discontinued Ops.")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE ROADMAP
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Right-click and select 'Update Field' in Microsoft Word to refresh dynamic page references if edited. LibreOffice automatically populates TOC fields during PDF export.", size=8.5)

    toc_outline = [
        ("1. Investment Thesis, Catalysts & Risk Framework", "Core HOLD thesis, 4 thesis pillars, Bear/Base/Bull matrix, 6–12M catalyst calendar, and risk assessment."),
        ("2. Company 101 — Business, History, Management & Industry", "Post-Mobility 4-division structure, 165-year heritage, 2025–2026 M&A/divestitures, executive bios, competitive moat, TAM, and risks."),
        ("3. Segment Deep-Dives & 3-Statement Financial Model", "FY2023A–FY2030E Continuing Operations revenue build, GAAP vs. Non-GAAP reconciliation, balance sheet, debt maturity wall, and capital return."),
        ("4. Valuation Analysis, Comps & Sum-of-the-Parts", "9.13% Gross-Cap WACC, TSM diluted shares, CME 27% Indices NCI bridge, DCF Perpetuity & Exit sensitivities, 8-peer comps, SOTP, and Football Field."),
        ("Appendix A: Extended Financial Model Schedules", "Full Consolidated Balance Sheet (with $0.00 checks) & Cash Flow Statement (FY2023A–FY2030E)."),
        ("Appendix B: Data Sources & References", "Primary SEC EDGAR filings (10-K, 10-Q, 8-K, DEF 14A) and market data sources with dated hyperlinks."),
        ("Appendix C: Disclosures & Important Disclaimers", "Draft status notice, non-advice disclaimer, methodology tags, and analyst review sign-off block."),
    ]
    add_table(doc, ["Report Section", "Scope & Key Analytical Deliverables"], toc_outline, font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS, CATALYSTS & RISK SUMMARY")
    add_body(doc, "We initiate coverage on **S&P Global Inc. (NYSE: SPGI)** with a **HOLD** rating and a **12-month blended price target of $473.11**, implying **+2.6% price upside** (**+3.4% total return** including the $3.88 annualized dividend) from the November 27, 2026 closing price of $461.24. S&P Global enters 2027 as a markedly higher-quality, purer financial-infrastructure compounder following the July 1, 2026 tax-free spin-off of Mobility Global (NYSE: MBGL) and the October 2025 $3.1B OSTTRA divestiture. Across its four continuing divisions—Ratings, S&P Dow Jones Indices, Energy (Platts & CERA), and Market Intelligence—the franchise generates **77.8% over-time recurring revenue**, **52.3% FY2026E Non-GAAP Adjusted Operating Margins**, and **~$6.0B+ in annual recurring free cash flow** fueling an aggressive **>$7.0B FY2026 share repurchase program**.")
    add_body(doc, "Despite unmistakable business quality, our disciplined multi-methodology valuation does not support a BUY rating at $461.24. With the **10-Year U.S. Treasury yield at 4.94%** (+90 bps YoY) lifting SPGI's spot gross-cap **WACC to 9.13%**—and SPGI's own November 18, 2026 $2.0B Senior Notes pricing at 5.60%–6.00%—our intrinsic Perpetuity Growth DCF (g = 3.00%, SBC fully expensed) values shares at **$377.65 (-18.1%)**. Conversely, relative and breakup frameworks point to **$470–$518/sh** (+2% to +12% upside), creating a classic valuation tug-of-war exacerbated by near-term execution uncertainty around the **October 27, 2026 Strategic Review of Capital IQ and Associated Data Businesses**. We recommend waiting for either long-end yield normalization (<=4.25%), value-accretive Capital IQ resolution, or a market pullback toward **$410–$420** before establishing an overweight position.")

    add_h2(doc, "Four Core Investment Pillars")
    add_bullet(doc, "**Pillar 1 — Pure-Play Post-Spin Margin & Benchmark Oligopoly:** Stripping out Mobility ($1.75B FY25 revenue, ~21% GAAP / ~41% Adj. EBITDA margin) leaves an elite benchmark portfolio where Ratings (67.2% 9M26 Adj. Operating Margin), S&P Dow Jones Indices (72.1%), and Energy (47.9%) generate ~75% of division operating profit on regulated, network-effect moats with multi-decade pricing power.")
    add_bullet(doc, "**Pillar 2 — $6.08 Trillion U.S. Corporate Refinancing Maturity Wall (2026–2030):** S&P Global Ratings tracks $13.07T of U.S. corporate debt, with $6.08T (47%) maturing through 2030—stepping up from $908B in 2026 to $1.12T in 2027 and peaking at $1.46T in 2028 (where high-fee speculative-grade maturities surge from 18% to 41%). Combined with private-credit ratings expansion, this underpins our Base Case 7.1% Ratings 5-year revenue CAGR.")
    add_bullet(doc, "**Pillar 3 — Capital IQ Strategic Review & Pivot Toward AI-Ready Proprietary Data:** Generative AI poses a structural headwind to per-seat financial terminals (evidenced by FactSet's compression to 14.9x Forward P/E). CEO Martina Cheung's October 27, 2026 Strategic Review of Capital IQ signals proactive capital stewardship—positioning SPGI to separate or partner seat-heavy desktop workflows while retaining non-replicable AI grounding feeds (Kensho Data, Visible Alpha, $1.8B With Intelligence private-markets datasets, and Platts/CERA/datacenterHawk).")
    add_bullet(doc, "**Pillar 4 — High-Velocity Capital Return & Balance Sheet Fortress:** Funded by ~$5B–$7.5B annual FCF attributable to SPGI plus $1,974M in Mobility separation debt proceeds, SPGI is executing >$7.0B in FY2026 buybacks ($4.1B YTD through Q3; $2.6B Q3 ASR completed Oct 26 at $412.99/sh), driving ~4–5% annual share-count reduction while preserving conservative ~1.4x–1.6x Net Debt/EBITDA (well below the 4.0x credit facility covenant) and a 50+ year Dividend Aristocrat track record.")

    add_h2(doc, "Upcoming 6–12 Month Catalyst Calendar")
    cat_rows = [
        ["Dec 2, 2026", "UBS Global Technology & AI Conference", "CEO Martina Cheung commentary on Kensho AI monetization & Capital IQ strategic review scope."],
        ["Dec 8, 2026", "Goldman Sachs Financial Services Conference", "Management color on Q4 debt issuance pace amid ~5% 10Y UST & FY2027 buyback cadence."],
        ["Q1 2027", "Retirement of $1,748M 2027 Senior Notes", "Deployment of Nov 18, 2026 $2.0B Senior Notes proceeds to retire 2.95% & 2.45% maturities."],
        ["Feb 2027", "Q4 & FY2026 Earnings + FY2027 Guidance", "Key test of FY27 Ratings issuance assumptions, Indices ETF/ETD trends, and MI organic growth."],
        ["1H 2027", "Capital IQ Strategic Review Resolution", "Potential spin-off, divestiture, or strategic JV announcement unlocking $518/sh SOTP value."],
    ]
    add_table(doc, ["Date / Window", "Catalyst Event", "Analytical Significance & Stock Impact"], cat_rows, font_size=8.2,
              source_note="S&P Global Investor Relations press releases (Nov 20, 2026) & Q3 2026 Form 10-Q.")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM PROSE FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS MODEL, HISTORY, MANAGEMENT & INDUSTRY")
    research_text = RESEARCH_MD.read_text(encoding="utf-8")
    # Strip document title header & TOC, start at "## 1. COMPANY OVERVIEW" and stop before "## 10. DATA SOURCES"
    m_start = research_text.find("## 1. COMPANY OVERVIEW")
    m_end = research_text.find("## 10. DATA SOURCES")
    body_t1 = research_text[m_start:m_end].strip()
    t1_charts = {
        "1. COMPANY OVERVIEW": [
            ("chart_05_revenue_durability_mix.png", "Figure 5 — Continuing Operations 9M 2026 Revenue Durability & Type Disaggregation", "Q3 2026 Form 10-Q Note 11 (Nine Months Ended Sept 30, 2026)."),
        ],
        "6. INDUSTRY OVERVIEW & STRUCTURAL DRIVERS": [
            ("chart_07_us_corporate_maturity_wall.png", "Figure 7 — S&P-Rated U.S. Corporate Debt Maturity Wall ($6.08T Across 2026–2030)", "S&P Global Ratings Credit Trends (2026); HY split interpolated from 2026/2028 disclosures [ASSUMPTION]."),
        ],
        "7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT": [
            ("chart_15_relative_share_performance.png", "Figure 15 — 3-Year Relative Share Price Performance: SPGI vs. Key Peers & S&P 500", "Yahoo Finance daily closing prices (2023-11-27 to 2026-11-27)."),
        ],
    }
    render_md_section(doc, body_t1, chart_hooks=t1_charts)

    # =========================================================================
    # SECTION 3: SEGMENT DEEP-DIVES, FINANCIAL PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO FRAMEWORK")

    add_h2(doc, "3.1 Continuing Operations Top-Line & Segment Revenue Build (FY2023A–FY2030E)")
    add_body(doc, "All historical and projected financial statements in our model reflect **Continuing Operations excluding Mobility Global** (spun off July 1, 2026 and reclassified to Discontinued Operations per the October 23, 2026 Form 8-K and Q3 2026 Form 10-Q) and incorporate the **July 6, 2026 segment reorganization** (transferring $226M of FY2025 Maritime & Trade and 451 Research revenue from Market Intelligence to Energy, and moving Credit Analytics into Ratings). In Base Case, we project continuing-operations revenue to expand from **$13,589M in FY2025A** to **$14,708M in FY2026E (+8.2% YoY, squarely within management's 7.4%–8.4% guidance)** and **$19,259M by FY2030E (7.2% 5-year CAGR)** `[ASSUMPTION]`.")

    # Segment Revenue Table (FY23A–FY30E) directly from Revenue Model
    seg_hdrs = ["Segment Revenue ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rc_idx = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    seg_rows = [
        ["Ratings — Transaction"] + [fm_curr(ws_rev.cell(6, c).value) for c in rc_idx],
        ["Ratings — Non-Transaction"] + [fm_curr(ws_rev.cell(7, c).value) for c in rc_idx],
        ["Total S&P Global Ratings"] + [fm_curr(ws_rev.cell(8, c).value) for c in rc_idx],
        ["Indices — Asset-Linked Fees"] + [fm_curr(ws_rev.cell(11, c).value) for c in rc_idx],
        ["Indices — ETD & Data Subs"] + [fm_curr(ws_rev.cell(12, c).value) for c in rc_idx],
        ["Total S&P Dow Jones Indices"] + [fm_curr(ws_rev.cell(13, c).value) for c in rc_idx],
        ["S&P Global Energy (Platts & CERA)"] + [fm_curr(ws_rev.cell(16, c).value) for c in rc_idx],
        ["S&P Global Market Intelligence"] + [fm_curr(ws_rev.cell(19, c).value) for c in rc_idx],
        ["Eng. Solutions / Intersegment Elim."] + [fm_curr((ws_rev.cell(22, c).value or 0) + (ws_rev.cell(23, c).value or 0)) for c in rc_idx],
        ["TOTAL CONTINUING OPS REVENUE"] + [fm_curr(ws_rev.cell(25, c).value) for c in rc_idx],
        ["  Consolidated YoY Growth (%)"] + ["—"] + [fm_pct(ws_rev.cell(26, c).value) for c in rc_idx[1:]],
    ]
    add_table(doc, seg_hdrs, seg_rows, bold_rows=[2, 5, 6, 7, 9, 10], highlight_rows=[9], font_size=7.4,
              source_note="SPGI Financial Model (Revenue Model Tab); July 6 & Oct 23, 2026 Form 8-Ks; Q3 2026 Form 10-Q Note 11. Forward years [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Continuing Operations Revenue & YoY Growth Trajectory (FY2023A–FY2030E)", "Oct 23, 2026 Form 8-K, Q3 2026 Form 10-Q, SPGI Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Continuing Operations Revenue by Reportable Division (Stacked Area)", "July 6, 2026 Form 8-K/A Recast, Q3 2026 10-Q, SPGI Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Continuing Operations Revenue by Geographic Region (Stacked Bar)", "Q3 2026 Form 10-Q Note 11 (9M26 actual mix), FY2025 10-K Note 12, Revenue Model [ASSUMPTION].")

    add_h2(doc, "3.2 Division-Level Operating Assumptions & Margin Drivers")
    add_bullet(doc, "**S&P Global Ratings ($4,724M FY25A → $6,668M FY30E; 7.1% CAGR [ASSUMPTION]):** Transaction revenue grew +13.3% YoY in 9M 2026 ($2,135M) despite Q3 moderation (+1.3%) as 10-year Treasury yields climbed toward 5%. We model +9.5% FY26E Transaction growth followed by +6.0%–8.0% annually through FY30E anchored by the $6.08T U.S. corporate maturity wall, alongside steady +5.5%–7.0% Non-Transaction surveillance and private-credit fee growth. Adjusted operating margins remain elite at ~66%–68%.")
    add_bullet(doc, "**S&P Dow Jones Indices ($1,850M FY25A → $3,254M FY30E; 12.0% CAGR [ASSUMPTION]):** SPGI's fastest-growing, highest-margin engine (+18.8% YoY in 9M 2026 at 72.1% Adjusted Operating Margin). Asset-Linked Fees (+21.2% in 9M26) benefit from structural passive ETF inflows and equity market compounding, while ETD royalties (+19.7% in 9M26) capture sustained SPX/VIX options adoption under new CEO Catherine Clay. Note that CME Group owns 27% of this LLC, directly driving Net Income Attributable to NCI (-$349M FY25A → -$645M FY30E).")
    add_bullet(doc, "**S&P Global Energy ($2,525M FY25A Recast → $3,372M FY30E; 6.0% CAGR [ASSUMPTION]):** Following the September 1, 2026 divestiture of lower-growth geoscience/petroleum software to SLB ($200M gain) and acquisitions of Enertel AI and datacenterHawk, Energy is pivoting cleanly toward Platts commodity benchmarks (49%) and AI-power/grid & maritime intelligence (CERA, 51%), expanding Adjusted Operating Margins from 45.9% (FY25A) toward ~48%–50%.")
    add_bullet(doc, "**S&P Global Market Intelligence ($4,690M FY25A Recast → $6,253M FY30E; 5.9% CAGR [ASSUMPTION]):** Assumes full-year consolidation pending the October 27, 2026 Capital IQ Strategic Review. Growth is led by With Intelligence (high-teens private markets ACV), Visible Alpha, RatingsDirect/RatingsXpress feeds, and Enterprise Solutions (iLevel/WSO), partially offset by muted desktop seat growth (+6.0%–6.5% blended MI growth) and ongoing portfolio streamlining (EDM/thinkFolio sold Jan 2026). Adjusted Operating Margin expanded +200 bps to 35.0% in 9M 2026.")

    add_chart(doc, "chart_06_ratings_trans_vs_nontrans.png", "Figure 6 — S&P Global Ratings Transaction vs. Non-Transaction Revenue Mix (FY2023A–FY2030E)", "FY2025 10-K Note 12, Q3 2026 10-Q Note 11, SPGI Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_08_indices_growth_and_mix.png", "Figure 8 — S&P Dow Jones Indices Revenue Growth (Asset-Linked vs. ETD & Data)", "FY2025 10-K Note 12, Q3 2026 10-Q Note 11, SPGI Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_09_segment_adj_margins.png", "Figure 9 — Division Non-GAAP Adjusted Operating Margins: FY2025A Recast vs. 9M 2026A", "July 6, 2026 Form 8-K/A Recast; Q3 2026 Earnings Release Exhibit 5 (filed 2026-10-27).")

    add_h2(doc, "3.3 Consolidated Income Statement & Explicit GAAP vs. Non-GAAP Reconciliation")
    add_body(doc, "Per strict research-integrity standards, we separate **GAAP** and **Non-GAAP Adjusted** profitability explicitly. The primary divergence between SPGI's GAAP Operating Profit and Adjusted Operating Profit is **deal-related intangible amortization** (~$800M in FY2026E, or $2.04/sh after-tax, stemming largely from the 2022 IHS Markit merger and 2025 With Intelligence acquisition), alongside non-recurring 2025–2026 disposition gains ($273M OSTTRA gain in FY25; $386M SLB/STG gains in 9M 2026) and restructuring severance. Crucially, **Stock-Based Compensation (~1.2% of revenue, $176M–$231M/yr) remains fully expensed inside Operating-Related and S&G Expenses across both GAAP EBIT and our DCF UFCF projections**.")

    is_hdrs = ["Income Statement ($M, ex EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_idx = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    is_rows = [
        ["Revenue (Continuing Ops)"] + [fm_curr(ws_is.cell(6, c).value) for c in is_idx],
        ["Operating-Related Exp (incl SBC)"] + [fm_curr(ws_is.cell(8, c).value) for c in is_idx],
        ["Selling & General Exp (incl SBC)"] + [fm_curr(ws_is.cell(9, c).value) for c in is_idx],
        ["Depreciation & Deal Amortization"] + [fm_curr(ws_is.cell(10, c).value + ws_is.cell(11, c).value) for c in is_idx],
        ["(Gain)/Loss on Dispositions & EqInc"] + [fm_curr(ws_is.cell(13, c).value + ws_is.cell(14, c).value) for c in is_idx],
        ["GAAP Operating Profit (EBIT)"] + [fm_curr(ws_is.cell(15, c).value) for c in is_idx],
        ["Recurring GAAP EBIT (ex-Gains)"] + [fm_curr(ws_is.cell(17, c).value) for c in is_idx],
        ["Recurring GAAP EBITDA"] + [fm_curr(ws_is.cell(19, c).value) for c in is_idx],
        ["  Recurring EBITDA Margin (%)"] + [fm_pct(ws_is.cell(20, c).value) for c in is_idx],
        ["Interest Expense, net"] + [fm_curr(ws_is.cell(22, c).value) for c in is_idx],
        ["Provision for Income Taxes"] + [fm_curr(ws_is.cell(24, c).value) for c in is_idx],
        ["Less: Net Income to NCI (27% CME)"] + [fm_curr(ws_is.cell(26, c).value) for c in is_idx],
        ["GAAP Net Income to SPGI"] + [fm_curr(ws_is.cell(27, c).value) for c in is_idx],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{float(ws_is.cell(29, c).value):.1f}" for c in is_idx],
        ["GAAP Diluted EPS ($)"] + [fm_eps(ws_is.cell(30, c).value) for c in is_idx],
        ["Non-GAAP Adj. Operating Profit"] + [fm_curr(ws_is.cell(36, c).value) for c in is_idx],
        ["  Non-GAAP Adj. Op Margin (%)"] + [fm_pct(ws_is.cell(37, c).value) for c in is_idx],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fm_eps(ws_is.cell(40, c).value) for c in is_idx],
        ["Memo: Stock-Based Comp (in OpEx)"] + [fm_curr(ws_is.cell(42, c).value) for c in is_idx],
    ]
    add_table(doc, is_hdrs, is_rows, bold_rows=[0, 5, 7, 12, 14, 15, 17], highlight_rows=[7, 17], font_size=7.2,
              source_note="SPGI Financial Model (Income Statement Tab); Oct 23, 2026 Form 8-K; Q3 2026 Form 10-Q. Forward years [ASSUMPTION].")

    add_chart(doc, "chart_10_profitability_margins_trend.png", "Figure 10 — Consolidated Margin Trajectory: GAAP vs. Recurring EBITDA vs. Non-GAAP Adjusted", "Oct 23, 2026 Form 8-K, Q3 2026 10-Q, Income Statement Model [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_gaap_vs_adjusted.png", "Figure 11 — GAAP vs. Non-GAAP Adjusted Diluted EPS Trajectory (FY2023A–FY2030E)", "Oct 23, 2026 Form 8-K, Q3 2026 ER Guidance, Income Statement Model [ASSUMPTION].")

    add_h2(doc, "3.4 Cash Flow, Capital Allocation & Post-Spin Balance Sheet / Debt Profile")
    add_body(doc, "S&P Global is an extraordinary cash generator requiring minimal capital intensity (~1.1% CapEx/Revenue, or $155M–$165M in FY2026E guidance). In Base Case, **Free Cash Flow Attributable to SPGI** (defined strictly per management as CFO less CapEx less NCI cash distributions) expands from **$4,716M in FY2026E** (depressed slightly by Q1–Q3 working capital & restructuring cash outflows) to **$5,928M in FY2027E** and **$7,505M by FY2030E** (~114% conversion of GAAP Net Income, driven by ~$640M–$800M non-cash deal amortization).")
    add_body(doc, "Following the July 1, 2026 Mobility separation—which transferred **$1,974M** in debt proceeds back to SPGI while removing $12.96B in Mobility assets (including $8.86B goodwill and $3.75B intangibles) and $9.75B in Retained Income—SPGI's September 30, 2026 balance sheet held **$2,441M Cash**, **$13,062M Gross Debt** ($2,448M short-term including $700M commercial paper and $1,748M 2027 maturities + $10,614M long-term notes), and **$5,348M Redeemable NCI** (CME's 27% Indices fair-value mark). On **November 18, 2026**, SPGI issued **$2.0B of Senior Notes** ($750M 5.60% due 2031, $600M 5.80% due 2034, $650M 6.00% due 2036), pre-funding 2027 maturities and supporting >$7.0B in FY2026 share repurchases while holding Net Debt/EBITDA comfortably at **1.4x–1.6x** (below management's 2.0x–2.5x long-term target and far inside the 4.0x credit facility covenant).")

    add_chart(doc, "chart_12_fcf_and_capital_return.png", "Figure 12 — Free Cash Flow, Capital Returns (Buybacks & Dividends) & Share Count Reduction", "FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement Model [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_profile.png", "Figure 13 — Senior Notes Maturity Wall (incl. Nov 2026 $2.0B Notes) & Leverage Trajectory", "Q3 2026 Form 10-Q Note 4; Form 8-K filed 2026-11-17; Balance Sheet Model.")

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis")
    sc_hdrs = ["Scenario Metric (Workbook Case Toggle)", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    sc_rows = [
        ["Blended 12M Target Price ($/sh)", "$375.21 (-18.7%)", "$473.11 (+2.6%)", "$545.42 (+18.3%)"],
        ["Implied Investment Rating", "SELL", "HOLD", "BUY"],
        ["FY2025A–FY2030E Revenue CAGR", "3.5%", "7.2%", "9.4%"],
        ["FY2026E / FY2027E Revenue ($M)", "$14,490 / $14,687", "$14,708 / $15,815", "$14,898 / $16,496"],
        ["FY2030E Recurring GAAP EBIT Margin", "48.2%", "51.2%", "54.5%"],
        ["FY2027E / FY2030E Adjusted Diluted EPS", "$17.17 / $20.79", "$20.01 / $28.16", "$21.68 / $34.22"],
        ["FY2026E–FY2030E Cumulative FCF to SPGI", "$25.97B", "$31.61B", "$35.53B"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "2.50% / 17.5x", "3.00% / 19.5x", "3.25% / 21.5x"],
        ["DCF Perpetuity / DCF Exit Multiple ($/sh)", "$266.67 / $356.65", "$377.65 / $511.60", "$459.64 / $651.51"],
    ]
    add_table(doc, sc_hdrs, sc_rows, bold_rows=[0, 1, 5, 8], highlight_rows=[0], font_size=8.1,
              source_note="SPGI Financial Model (Assumptions & Drivers Case 1/2/3 live recalculation; Balance Sheet = $0.00 check across all 3 scenarios).")
    add_chart(doc, "chart_14_scenario_revenue_eps.png", "Figure 14 — Bear / Base / Bull Scenario Analysis: Revenue & Blended Price Targets", "SPGI Financial Model (Cases 1–3); Market close 2026-11-27.")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS, COMPS & SOTP
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS — DCF, COMPARABLES & SUM-OF-THE-PARTS")
    val_text = VAL_MD.read_text(encoding="utf-8")
    v_start = val_text.find("## 1. EXECUTIVE VALUATION SUMMARY")
    v_end = val_text.find("## 5. SCENARIO ANALYSIS")
    body_t3 = val_text[v_start:v_end].strip()
    t3_charts = {
        "3. WACC BUILD & INTRINSIC DCF ANALYSIS": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 16 — 5x5 DCF Perpetuity Sensitivity Heatmap (WACC vs. Terminal Growth g)", "SPGI Financial Model (DCF!B80:G85 live SUMPRODUCT formulas)."),
            ("chart_29_dcf_value_bridge.png", "Figure 17 — DCF Enterprise-to-Equity Valuation Bridge Waterfall (Exit Multiple Basis)", "SPGI Financial Model (DCF Tab); Q3 2026 Form 10-Q Sept 30 balance sheet bridge."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS & SUM-OF-THE-PARTS (SOTP)": [
            ("chart_30_comps_margin_vs_multiple.png", "Figure 18 — Peer Valuation Benchmarking: LTM EBITDA Margin vs. NTM EV/EBITDA", "Yahoo Finance market multiples as of 2026-11-27 close; SPGI Continuing Ops per Model."),
            ("chart_31_sotp_valuation_bridge.png", "Figure 19 — Sum-of-the-Parts (SOTP) Valuation & Explicit $11.26B CME 27% Indices NCI Deduction", "SPGI Financial Model (Comps & SOTP Tab, FY27E Segment EBITDA multiples)."),
        ],
    }
    render_md_section(doc, body_t3, chart_hooks=t3_charts)

    add_h2(doc, "4.5 Valuation Summary & Football Field Synthesis")
    add_body(doc, "Blending our five institutional methodologies—**25% Perpetuity DCF ($377.65), 25% Exit-Multiple DCF ($511.60), 20% NTM EV/EBITDA Comps ($512.66), 15% Forward Adjusted P/E Comps ($470.55), and 15% Post-Spin SOTP ($517.90)**—produces our **12-Month Price Target of $473.11 (+2.6% price upside; +3.4% total return)**, placing SPGI squarely in our **HOLD (-10% to +15%)** rating band. As illustrated in Figure 20, shares currently sit near the center of our weighted football field range ($408.88–$548.70), reflecting a market that has largely priced in FY2026–FY2027 operational execution while awaiting clarity on long-end Treasury yields and the Capital IQ Strategic Review.")
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20 — S&P Global Valuation Football Field Across 5 Institutional Methodologies", "SPGI Financial Model (Executive Summary, DCF, Comps & SOTP Tabs); Market close 2026-11-27.")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BS & CF)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: EXTENDED 3-STATEMENT MODEL SCHEDULES")

    add_h2(doc, "A.1 Consolidated Balance Sheet (FY2024A–FY2030E; $0.00 Balance Checks)")
    bs_hdrs = ["Balance Sheet ($M)", "FY24A", "FY25A", "Q3'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_cols = list(range(2, 10))
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fm_curr(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Accounts Receivable, net"] + [fm_curr(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Prepaid, HFS & Disc Ops (Current)"] + [fm_curr((ws_bs.cell(8, c).value or 0) + (ws_bs.cell(9, c).value or 0)) for c in bs_cols],
        ["Total Current Assets"] + [fm_curr(ws_bs.cell(10, c).value) for c in bs_cols],
        ["Goodwill"] + [fm_curr(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Other Intangible Assets, net"] + [fm_curr(ws_bs.cell(14, c).value) for c in bs_cols],
        ["PP&E, ROU, Eq. Inv., Other & Disc Ops"] + [fm_curr(sum(ws_bs.cell(r, c).value or 0 for r in (11, 12, 15, 16, 17))) for c in bs_cols],
        ["TOTAL ASSETS"] + [fm_curr(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Short-Term Debt & Current Maturities"] + [fm_curr(ws_bs.cell(23, c).value) for c in bs_cols],
        ["Unearned Revenue"] + [fm_curr(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Other Current Liabilities"] + [fm_curr(sum(ws_bs.cell(r, c).value or 0 for r in (21, 22, 24, 26, 27))) for c in bs_cols],
        ["Total Current Liabilities"] + [fm_curr(ws_bs.cell(28, c).value) for c in bs_cols],
        ["Long-Term Debt"] + [fm_curr(ws_bs.cell(29, c).value) for c in bs_cols],
        ["Deferred Tax & Other Non-Current Liab."] + [fm_curr(sum(ws_bs.cell(r, c).value or 0 for r in (30, 31, 32, 33))) for c in bs_cols],
        ["TOTAL LIABILITIES"] + [fm_curr(ws_bs.cell(34, c).value) for c in bs_cols],
        ["Redeemable NCI (CME 27% Indices FV)"] + [fm_curr(ws_bs.cell(36, c).value) for c in bs_cols],
        ["Total Shareholders' Equity (incl. Nonred NCI)"] + [fm_curr(ws_bs.cell(46, c).value) for c in bs_cols],
        ["TOTAL LIAB., REDEEMABLE NCI & EQUITY"] + [fm_curr(ws_bs.cell(47, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E)"] + [f"${float(ws_bs.cell(48, c).value):.2f}" for c in bs_cols],
        ["Net Debt / Recurring EBITDA (x)"] + [fm_mult(ws_bs.cell(54, c).value) for c in bs_cols],
    ]
    add_table(doc, bs_hdrs, bs_rows, bold_rows=[3, 7, 11, 14, 15, 16, 17, 18, 19], highlight_rows=[7, 17, 18], font_size=7.2,
              source_note="SPGI Financial Model (Balance Sheet Tab); FY2025 10-K; Q3 2026 Form 10-Q. FY26E reflects Nov 18, 2026 $2.0B Senior Notes.")

    add_h2(doc, "A.2 Consolidated Cash Flow Statement (FY2023A–FY2030E)")
    cf_hdrs = ["Cash Flow ($M)", "FY23A", "FY24A", "FY25A", "9M'26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_idx = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    cf_rows = [
        ["Net Income (Cont Ops from 9M26A)"] + [fm_curr(ws_cf.cell(6, c).value) for c in cf_idx],
        ["Depreciation & Amortization"] + [fm_curr(ws_cf.cell(7, c).value + ws_cf.cell(8, c).value) for c in cf_idx],
        ["Stock-Based Compensation"] + [fm_curr(ws_cf.cell(9, c).value) for c in cf_idx],
        ["Deferred Taxes, Non-Cash & ΔNWC"] + [fm_curr(ws_cf.cell(10, c).value + ws_cf.cell(11, c).value + ws_cf.cell(12, c).value) for c in cf_idx],
        ["Cash Provided by Operating Activities (CFO)"] + [fm_curr(ws_cf.cell(13, c).value) for c in cf_idx],
        ["Capital Expenditures"] + [fm_curr(ws_cf.cell(16, c).value) for c in cf_idx],
        ["Acquisitions & Dispositions, net"] + [fm_curr(ws_cf.cell(17, c).value + ws_cf.cell(18, c).value) for c in cf_idx],
        ["Cash from Investing Activities (CFI)"] + [fm_curr(ws_cf.cell(19, c).value) for c in cf_idx],
        ["Net Debt & Revolver Issuance / (Repay)"] + [fm_curr(ws_cf.cell(22, c).value + ws_cf.cell(23, c).value) for c in cf_idx],
        ["Share Repurchases"] + [fm_curr(ws_cf.cell(26, c).value) for c in cf_idx],
        ["Common Dividends Paid"] + [fm_curr(ws_cf.cell(24, c).value) for c in cf_idx],
        ["Distributions to NCI Holders"] + [fm_curr(ws_cf.cell(25, c).value) for c in cf_idx],
        ["Mobility Debt Transfer / FX / Disc Ops"] + [fm_curr(ws_cf.cell(27, c).value + ws_cf.cell(29, c).value) for c in cf_idx],
        ["Ending Cash & Cash Equivalents"] + [fm_curr(ws_cf.cell(34, c).value) for c in cf_idx],
        ["Free Cash Flow Attributable to SPGI"] + [fm_curr(ws_cf.cell(37, c).value) for c in cf_idx],
    ]
    add_table(doc, cf_hdrs, cf_rows, bold_rows=[4, 7, 13, 14], highlight_rows=[4, 14], font_size=7.2,
              source_note="SPGI Financial Model (Cash Flow Statement Tab); FY2025 10-K; Q3 2026 Form 10-Q. Forward years [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    add_body(doc, "Every historical financial figure, corporate action, debt tranche, share count, and market multiple cited in this report has been verified from the primary SEC EDGAR filings and market data sources below:")
    sources = [
        ("S&P Global Inc. FY2025 Form 10-K (period ended Dec 31, 2025; filed Feb 11, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000006404026000013/spgi-20251231.htm"),
        ("S&P Global Inc. 2026 Definitive Proxy Statement — DEF 14A (filed Mar 31, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000110465926037380/tm261443-1_def14a.htm"),
        ("S&P Global Inc. Form 8-K/A — Pro Forma & Recast Segment Financial Results (filed Jul 6, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000110465926080571/tm2619099d2_ex99-1.htm"),
        ("S&P Global Inc. Form 8-K — Market Intelligence Operating Model & Mobility Separation (filed Jul 6, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000110465926080751/tm2619719d1_ex99-1.htm"),
        ("S&P Global Inc. Form 8-K — Unaudited Pro Forma Condensed Consolidated Statements FY23–1H26 (filed Oct 23, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000006404026000049/a630proformaupdate.htm"),
        ("S&P Global Inc. Q3 2026 Earnings Release & Capital IQ Strategic Review — Form 8-K Ex. 99 (filed Oct 27, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000006404026000053/spgi3q2026-earningsrelease.htm"),
        ("S&P Global Inc. Q3 2026 Form 10-Q (period ended Sep 30, 2026; filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000006404026000058/spgi-20260930.htm"),
        ("S&P Global Inc. Form 8-K — $2.0B Senior Notes Public Offering (filed Nov 17 & Nov 18, 2026)", "https://www.sec.gov/Archives/edgar/data/64040/000110465926128718/tm2619719d1_8k.htm"),
        ("S&P Global Inc. SEC EDGAR Submissions & XBRL CompanyFacts (CIK 0000064040)", "https://www.sec.gov/edgar/browse/?CIK=0000064040"),
        ("Yahoo Finance — SPGI, Peer Multiples (MCO, MSCI, FDS, VRSK, ICE, NDAQ, CME, TRI) & 10Y Treasury (^TNX) as of 2026-11-27", "https://finance.yahoo.com/quote/SPGI"),
    ]
    for idx, (label, url) in enumerate(sources, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{idx}. {label} — ")
        r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_bullet(doc, "**Draft Status & Internal Review Only:** This document is a preliminary research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared solely to support internal institutional equity research workflows. It has not been approved by a supervisory research principal and must not be published, redistributed externally, or relied upon for live trading decisions prior to full human analyst verification.", marker="1. ")
    add_bullet(doc, "**Not Investment Advice or Solicitation:** Nothing in this draft report or its accompanying Excel model constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security, including S&P Global Inc. (NYSE: SPGI) or Mobility Global Inc. (NYSE: MBGL). Investing in public equities involves risk of capital loss.", marker="2. ")
    add_bullet(doc, "**Methodology, Assumptions & Non-GAAP Disclosure:** Historical continuing-operations figures are sourced directly from S&P Global's primary SEC filings (FY2025 Form 10-K, July 6 & October 23, 2026 Form 8-Ks, and Q3 2026 Form 10-Q). All forward projections, scenario parameters, TAM estimates, WACC ERP inputs, and SOTP segment multiples are explicit analyst estimates (`[ASSUMPTION]`). GAAP and Non-GAAP Adjusted metrics are explicitly separated and reconciled; Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. Standardized 12-month rating bands: BUY (>= +15% expected price return), HOLD (-10% to +15%), SELL (<= -10%).", marker="3. ")
    add_bullet(doc, "**Timeliness & Subsequent Events:** Market prices, peer multiples, beta, and 10-Year U.S. Treasury yields are anchored to the November 27, 2026 close. The report reflects all material SEC filings through November 28, 2026, including the July 1, 2026 Mobility Global spin-off, the October 27, 2026 Capital IQ Strategic Review announcement, and the November 18, 2026 $2.0B Senior Notes offering.", marker="4. ")

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst / Research Principal", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Staging Date", "2026-11-28 (Market Close Anchor: 2026-11-27)"],
        ["Linked Audited Model", "research/companies/SPGI/models/SPGI_Financial_Model_2026-11-28.xlsx (1,679 formulas, 0 errors, PASS)"],
    ]
    add_table(doc, ["Governance & Sign-Off Field", "Status / Attribution"], sign_rows, bold_rows=[0, 1], font_size=8.5)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
