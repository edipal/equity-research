#!/usr/bin/env python3
"""
Ross Stores, Inc. (ROST) — Task 5 Institutional Initiation Report Assembly (.docx)
Generates: research/companies/ROST/reports/ROST_Initiation_Report_2026-11-28.docx

Reads:
  - Recalculated Excel model (data_only=True): ROST_Financial_Model_2026-11-28.xlsx
  - Task 1 Company Research prose: ROST_Research_Document_2026-11-28.md
  - Task 3 Valuation Analysis prose: ROST_Valuation_Analysis_2026-11-28.md
  - Task 4 300-DPI PNG charts: reports/charts/*.png (embedded <= 6.0" width)
"""

import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/ROST")
MODEL_PATH = BASE_DIR / "models/ROST_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE_DIR / "reports/ROST_Research_Document_2026-11-28.md"
TASK3_PATH = BASE_DIR / "reports/ROST_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/ROST_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
PALE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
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
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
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


def add_formatted_runs(p, text, font_size=9.5, base_color=DARK_RGB):
    """Parse lightweight markdown bold/italic/code into clean native Word runs with zero raw tokens."""
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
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
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_heading_styled(doc, text, level=1):
    p = doc.add_paragraph()
    p.style = doc.styles[f"Heading {level}"]
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        # Bottom accent border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.5)
        r.font.color.rgb = DARK_RGB
    return p


def add_body_p(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text, bullet="■", font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.color.rgb = NAVY_RGB
    rb.bold = True
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, fname, caption, source, width_in=5.9):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(7)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers, rows, title=None, source=None, bold_rows=None, highlight_rows=None, right_align_from=1, font_size=8.2):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(7)
        tp.paragraph_format.space_after = Pt(2.5)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 60, 60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = PALE_HEX if is_hi else (LGREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, 40, 40, 60, 60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.italic = True; sr.font.color.rgb = GREY_RGB
    return tbl


def render_md_section(doc, md_text, heading_level_offset=1, chart_hooks=None):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.strip().splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = [[c.strip().replace("**", "").replace("*", "").replace("`", "") for c in row.strip("|").split("|")] for row in tbl_lines]
            if len(parsed) >= 3:
                hdrs = parsed[0]
                body = parsed[2:]
                add_styled_table(doc, hdrs, body, right_align_from=99, font_size=8.0)
            continue
        if ln.startswith("#### "):
            txt = ln[5:].strip().replace("**", "")
            add_heading_styled(doc, txt, level=min(3, 2 + heading_level_offset))
        elif ln.startswith("### "):
            txt = ln[4:].strip().replace("**", "")
            add_heading_styled(doc, txt, level=min(3, 1 + heading_level_offset))
            if txt in chart_hooks:
                for fn, cap, src in chart_hooks[txt]:
                    add_chart(doc, fn, cap, src)
        elif ln.startswith("## "):
            txt = ln[3:].strip().replace("**", "")
            add_heading_styled(doc, txt, level=min(3, heading_level_offset))
            if txt in chart_hooks:
                for fn, cap, src in chart_hooks[txt]:
                    add_chart(doc, fn, cap, src)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), bullet="•")
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), bullet="▪")
        else:
            add_body_p(doc, ln)
        i += 1


def fmt_c(v, dec=1):
    if v is None: return "-"
    return f"${v:,.{dec}f}" if v >= 0 else f"(${abs(v):,.{dec}f})"

def fmt_n(v, dec=1):
    if v is None: return "-"
    return f"{v:,.{dec}f}" if v >= 0 else f"({abs(v):,.{dec}f})"

def fmt_p(v, dec=1):
    if v is None: return "-"
    return f"{v*100:.{dec}f}%"

def fmt_x(v):
    if v is None or isinstance(v, str): return str(v or "-")
    return f"{v:.1f}x"


def build_report():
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

    cur_px = ws_dcf["C7"].value
    tgt_px = ws_val["C15"].value
    px_ret = ws_val["C16"].value
    tot_ret = ws_val["C18"].value
    rating = ws_val["C19"].value
    mkt_cap = ws_dcf["C12"].value / 1000.0
    clean_ev = ws_dcf["C18"].value / 1000.0
    net_cash = (ws_dcf["C16"].value - ws_dcf["C13"].value) / 1000.0
    wacc_v = ws_wacc["C30"].value
    tg_v = ws_dcf["C20"].value
    perp_px = ws_dcf["C56"].value
    exit_px = ws_dcf["C70"].value

    doc = docx.Document()
    # Page setup: Letter, 0.75" margins -> 7.0" printable width (charts capped at <= 6.0" per spec!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("ROSS STORES, INC. (NASDAQ: ROST)  |  INITIATING COVERAGE  |  2026-11-28")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = GREY_RGB

        # Running Footer (Mandatory DRAFT Notice + Page X of Y)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.bold = True; r1.font.color.rgb = RED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(8.0); r2.font.color.rgb = GREY_RGB
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Prominent DRAFT Compliance Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.cell(0, 0)
    shade_cell(dc, RED_HEX)
    set_cell_margins(dc, 50, 50, 100, 100)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(9.5); dr.bold = True; dr.font.color.rgb = WHITE_RGB

    # Header Masthead Table (INITIATING COVERAGE + Rating Box)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    mast.columns[0].width = Inches(4.7)
    mast.columns[1].width = Inches(2.3)

    c0 = mast.cell(0, 0)
    shade_cell(c0, NAVY_HEX)
    set_cell_margins(c0, 90, 90, 120, 100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(2)
    r_ic = p0.add_run("INITIATING COVERAGE  |  U.S. CONSUMER DISCRETIONARY\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(9.0); r_ic.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_nm = p0.add_run("Ross Stores, Inc. (NASDAQ: ROST)\n")
    r_nm.font.name = "Calibri"; r_nm.font.size = Pt(17.5); r_nm.bold = True; r_nm.font.color.rgb = WHITE_RGB
    r_sub = p0.add_run("Wide-Moat Off-Price Compounder Priced for Perfection; Initiating at SELL ($188 PT)")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.italic = True; r_sub.font.color.rgb = WHITE_RGB

    c1 = mast.cell(0, 1)
    shade_cell(c1, SUBHDR_HEX)
    set_cell_margins(c1, 80, 80, 100, 100)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r_rt = p1.add_run(f"RATING: {rating}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(15.0); r_rt.bold = True; r_rt.font.color.rgb = RED_RGB
    r_tp = p1.add_run(f"12M Target Price: ${tgt_px:.2f}\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(11.0); r_tp.bold = True; r_tp.font.color.rgb = NAVY_RGB
    r_cp = p1.add_run(f"Price (2026-11-27): ${cur_px:.2f}\nImplied Total Return: {tot_ret*100:+.1f}%")
    r_cp.font.name = "Calibri"; r_cp.font.size = Pt(9.0); r_cp.bold = True; r_cp.font.color.rgb = DARK_RGB

    # Key Snapshot Bar (Analyst Placeholder + Market Stats)
    meta_rows = [
        ["Analyst:", "[ANALYST NAME — REVIEW REQUIRED]", "Market Cap:", f"${mkt_cap:.2f}B", "52-Week Range:", "$174.90 – $254.74"],
        ["Report Date:", "2026-11-28 (Prices 2026-11-27)", "Clean EV (Ex-Leases):", f"${clean_ev:.2f}B", "FY27E P/E / EV/EBITDA:", f"{ws_comp['M40'].value:.1f}x / {ws_comp['K40'].value:.1f}x"],
        ["Fiscal Year-End:", "Jan 31 (FY25A = Jan 31, 2026)", "Net Cash (Q3 FY26A):", f"+${net_cash:.2f}B", "FY27E Div. Yield / WACC:", f"{ws_val['C17'].value*100:.1f}% / {wacc_v*100:.2f}%"],
    ]
    add_styled_table(doc, ["Coverage & Market Snapshot", "", "Valuation Scale", "", "Key Trading Metrics", ""], meta_rows, right_align_from=99, font_size=8.0)

    # 4 Quantified Executive Thesis Bullets
    add_bullet_p(
        doc,
        f"**Initiating at SELL with a $188.00 12-Month Target Price ({px_ret*100:+.1f}% price / {tot_ret*100:+.1f}% total return):** "
        f"Ross Stores is an elite, wide-moat (4.8/5) off-price franchise delivering standout FY2026 execution under CEO Jim Conroy (+11% 9M comps, record 115 new stores, 2,377 total units). "
        f"However, at $224.21 (24.9x FY27E P/E, 16.1x FY27E Clean EV/EBITDA—above global leader TJX at 15.4x) in a 4.94% 10Y Treasury regime (WACC 9.12%), shares trade within 1.4% of our Bull Case ($227.32), leaving asymmetric valuation downside.",
        font_size=9.0,
    )
    add_bullet_p(
        doc,
        f"**Lapping One-Time $253M ($0.60/sh) IEEPA Tariff Refunds Creates an Optical FY2027E Growth Pause:** "
        f"Management's raised FY2026 GAAP EPS guidance ($8.75–$8.84; our Base Case: $8.78) embeds a non-recurring Q2 FY2026 Supreme Court IEEPA tariff recovery (+99 bps to FY26E gross margin). "
        f"Stripping out the windfall, FY2026E normalized EPS is $8.18 (12.86% Adj. EBIT margin); while underlying earnings grow a healthy +10.1% to $9.01 in FY2027E, headline GAAP EPS decelerates to +2.6% YoY against a formidable 15% two-year comp stack.",
        font_size=9.0,
    )
    add_bullet_p(
        doc,
        f"**Structural Moat & 3,600-Store Runway Remain Fully Intact:** "
        f"Ross's 800+ opportunistic buyers, 36%–41% packaway engine, zero e-commerce fulfillment drag (~15.9% SG&A), ~90% vendor trade-credit inventory funding, and $3.16B net-cash fortress support ~115–122 net openings/yr toward management's 3,600 domestic store target (2,900 Ross + 700 dd's), led by high-productivity Northeast expansion (70%–75%+ first-year volumes).",
        font_size=9.0,
    )
    add_bullet_p(
        doc,
        f"**Disciplined Entry Zone Near $180–$188:** "
        f"Our $188.00 blended target (65% DCF: Perpetuity ${perp_px:.2f} & Exit Multiple ${exit_px:.2f}; 35% Comps: NTM EV/EBITDA $202.70 & NTM P/E $202.73) aligns closely with our probability-weighted expected value ($186.62: Bear $141.79 / Base $188.00 / Bull $227.32). We would revisit constructively on a valuation reset toward $180–$188.",
        font_size=9.0,
    )

    # Page 1 Figure 1 Stock Chart (compact 5.6" so Page 1 fits tightly!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — Ross Stores (ROST) 24-Month Share Price & Relative Performance",
              "Yahoo Finance (2026-11-27 close: $224.21); Analyst Model Target Price ($188.00).", width_in=5.5)

    # Page 1 Financial Summary Table (FY2023A–FY2028E)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_n(ws_is.cell(5, c).value, 0) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in p1_cols],
        ["  Comparable Store Sales (%)"] + [fmt_p(ws_rev.cell(15, c).value) for c in p1_cols],
        ["Adjusted EBIT (Ex-One-Time, $M)"] + [fmt_n(ws_is.cell(18, c).value, 0) for c in p1_cols],
        ["  Adjusted EBIT Margin (%)"] + [fmt_p(ws_is.cell(19, c).value) for c in p1_cols],
        ["Adjusted EBITDA (SBC Exp., $M)"] + [fmt_n(ws_is.cell(23, c).value, 0) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_c(ws_is.cell(37, c).value, 2) for c in p1_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_c(ws_is.cell(38, c).value, 2) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_n(ws_cf.cell(33, c).value, 0) for c in p1_cols],
        ["Ending Store Count"] + [f"{int(ws_rev.cell(11, c).value):,}" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, title="Table 1 — Financial Summary & Forecast Snapshot (Base Case [ASSUMPTION])",
                     source="Ross Stores SEC 10-K/8-K & Analyst Financial Model (FY26E GAAP EPS includes $0.60 one-time IEEPA tariff refund).",
                     bold_rows=[0, 3, 6, 7], highlight_rows=[7], font_size=8.0)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(10)
    add_field(toc_run, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "(Table of Contents dynamically populated on document/PDF render. All projections are tagged [ASSUMPTION] and staged strictly as DRAFT for internal analyst review.)", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. INVESTMENT THESIS & KEY DEBATES", level=1)

    add_heading_styled(doc, "1.1 Core Call: Exceptional Franchise, Unforgiving Valuation", level=2)
    add_body_p(
        doc,
        "We initiate coverage on Ross Stores, Inc. (NASDAQ: ROST) with a **SELL** rating and a **12-month Target Price of $188.00**, "
        "representing **-16.2% price downside** and **-15.3% expected total return** (including a +0.9% FY2027E dividend yield) from the November 27, 2026 closing price of $224.21. "
        "Our rating is strictly **valuation-driven**, not a bearish indictment of the underlying business. On fundamental quality, Ross Stores earns one of the highest moat assessments in U.S. retail (**4.8/5.0 Moat, 4.0/5.0 Prospects**): "
        "its opportunistic buying scale (>800 merchants), 36%–41% packaway inventory flywheel, zero e-commerce cost advantage (~15.9% SG&A), ~90% vendor trade-credit inventory financing, and $3.16 billion net-cash fortress generate ~35%+ returns on invested capital and extraordinary recession resilience."
    )
    add_body_p(
        doc,
        "Yet equity returns depend on the price paid relative to discounted cash flows. Following an extraordinary FY2026 operating surge (+11% 9M comparable store sales, +15% YTD revenue growth, and a company-record 115 new store openings) "
        "that lifted ROST shares to $224.21 (~24.9x our FY2027E EPS of $9.01 and ~16.1x FY2027E Clean EV/EBITDA—above global off-price leader TJX at 15.4x NTM EV/EBITDA), the market now capitalizes peak cyclical comp velocity into perpetuity at a time when the 10-Year U.S. Treasury yield stands at **4.94%** (`WACC = 9.12%`). "
        "At $224.21, investors are paying virtually our **Bull Case Blended Target ($227.32)** while absorbing **-36.8% downside** to our **Bear Case ($141.79)** if comps normalize toward 1.5%–2.5% or tariff/freight pressures re-emerge."
    )

    add_heading_styled(doc, "1.2 Four Pillars of Our Initiating Thesis", level=2)
    add_bullet_p(
        doc,
        "**Pillar 1 — Intrinsic DCF Value ($165.72 Perpetuity / $212.39 Exit Multiple) Flags Elevated Rate & Multiple Sensitivity:** "
        "Discounting five full forward years of Unlevered Free Cash Flow (FY2027E–FY2031E: $2.41B growing to $3.47B, keeping SBC as a real economic expense) at our gross-cap WACC of 9.12% and 2.75% terminal growth produces $165.72/share ($150.40–$185.11 across ±50 bps WACC / ±25 bps g). Even our more generous 14.5x Exit EV/EBITDA cross-check ($212.39, implying an aggressive 4.66% perpetual growth rate) sits -5.3% below today's price."
    )
    add_bullet_p(
        doc,
        "**Pillar 2 — Optical FY2027E GAAP Earnings Deceleration Following $253M One-Time IEEPA Tariff Refunds:** "
        "Following the February 2026 U.S. Supreme Court ruling invalidating 2025 IEEPA tariffs, Ross recognized a one-time $253M (~$0.60/share) contra-COGS refund in Q2 FY2026 (Q2 Form 10-Q). While management transparently flagged the $0.60 benefit inside its $8.75–$8.84 FY2026 GAAP EPS guidance (our Base Case: $8.78 GAAP / $8.18 Adj.), lapping this windfall slows headline GAAP EPS growth to just +2.6% in FY2027E ($9.01) even as underlying ex-IEEPA earnings compound +10.1%."
    )
    add_bullet_p(
        doc,
        "**Pillar 3 — Comp Normalization & Supply Chain Startup Costs Loom in FY2027:** "
        "Q4 FY2026 guidance already signals sequential moderation to +4%–5% comps (against a tough +9% Q4 FY25 lap), while domestic freight/fuel inflation (-25 bps Q3 margin drag), planned higher shrink, and the upcoming opening of Ross's ninth distribution center in Randleman, NC (1.8M sq. ft.) create near-term margin friction similar to the -25 bps Buckeye, AZ DC startup headwind in FY2025."
    )
    add_bullet_p(
        doc,
        "**Pillar 4 — Wide-Moat Compounding Makes $180–$188 a Prime Pullback Entry Zone:** "
        "We remain deeply constructive on CEO Jim Conroy's brand modernization, Northeast expansion (23 openings in FY26 including Massachusetts entry, driving 70%–75%+ first-year new store productivity), and dd's DISCOUNTS re-acceleration (26 FY26 openings). Our SELL rating is a call for valuation discipline—awaiting a pullback toward $180–$188 (~20x FY27E P/E) rather than chasing peak multiples."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM PROSE FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. COMPANY 101: ROSS STORES, INC. BUSINESS DEEP DIVE", level=1)

    t1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Split Task 1 into sections 1..9 cleanly (stop before Section 10 Data Sources, which goes in Appendix B!)
    sec_splits = re.split(r"(?=^## \d+\.\s+)", t1_raw, flags=re.MULTILINE)
    t1_chart_hooks = {
        "4. PRODUCTS, BANNERS & MERCHANDISING MODEL": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Merchandise Category (FY2021A–FY2031E)",
             "Ross Stores FY2025 Form 10-K Item 7 category mix; FY26E–FY31E Analyst Model [ASSUMPTION]."),
        ],
        "5. CUSTOMERS & GO-TO-MARKET": [
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Geographic Store Footprint by Region (FY2024A–FY2026E)",
             "Ross Stores FY2025 10-K Item 2 Store Locations Table & Q3 FY2026 Earnings Call."),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_16_peer_growth_vs_margin.png", "Figure 16 — Peer Operating Positioning: LTM Revenue Growth vs. EBITDA Margin",
             "Comparable Companies Tab (Yahoo Finance & SEC filings as of 2026-11-27; ROST Adj. Ex-IEEPA)."),
        ],
        "8. MARKET OPPORTUNITY (TAM & STORE RUNWAY)": [
            ("chart_05_store_expansion_runway.png", "Figure 5 — Dual-Banner Store Expansion Trajectory vs. 3,600-Store Target",
             "Ross Stores SEC Filings & Revenue Model Tab [ASSUMPTION]."),
            ("chart_15_tam_and_offprice_share.png", "Figure 15 — U.S. Off-Price Addressable Market & Big-3 Revenue Share",
             "SEC Filings (TJX, ROST, BURL) & Analyst Market Sizing [ASSUMPTION]."),
        ],
    }
    for chunk in sec_splits:
        if re.match(r"^## [1-9]\.\s+", chunk.strip()):
            # Demote H2 -> H2 (sub-sections under Section 2) and H3 -> H3
            render_md_section(doc, chunk, heading_level_offset=2, chart_hooks=t1_chart_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, MODEL PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_heading_styled(doc, "3.1 Historical Performance & FY2026 Inflection (FY2021A–LTM Q3 FY2026A)", level=2)
    add_body_p(
        doc,
        "Over the five-year historical span from FY2021A (ended January 29, 2022) through FY2025A (ended January 31, 2026), Ross Stores compounded net sales from $18,916.2M to $22,750.6M (+4.7% CAGR, navigating the FY2022 inflationary trough of $18,695.8M / -4% comps) "
        "while expanding store count from 1,923 to 2,267 (+344 net units) and lifting diluted EPS from $4.87 to $6.61 (+7.9% CAGR) via disciplined ~2%–3% annual share count reductions. "
        "In FY2026, execution inflected dramatically under CEO Jim Conroy: 9M FY2026 net sales surged +15.0% YoY to $18,531.3M (+11% comps; Q3 +8% comps on top of +7% prior year = 15% two-year stack), pushing LTM Q3 FY2026 revenue to **$25,166.8M** (+14.0% YoY) "
        "and LTM Adjusted Operating Income (excluding the $253M Q2 IEEPA tariff refund) to **$3,235.5M (12.9% Adj. EBIT margin; 15.0% Adj. EBITDA margin)**."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales ($B) & YoY Revenue Growth (FY2021A–FY2031E)",
              "Ross Stores SEC Filings & Income Statement Tab [ASSUMPTION].")
    add_chart(doc, "chart_06_comp_store_sales_stack.png", "Figure 6 — Comparable Store Sales Growth vs. 3.0% SG&A Leverage Threshold",
              "Ross Stores SEC Filings, Q4 FY24 Call & Revenue Model Tab [ASSUMPTION].")

    add_heading_styled(doc, "3.2 Key Base Case Forecast Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_bullet_p(doc, "**Store Expansion & Productivity:** FY2026E closes at 2,375 stores (1,992 Ross + 383 dd's, +108 net units following record 115 gross openings). From FY2027E–FY2031E, we model 110–122 net openings/year (85–92 Ross + 25–30 dd's), reaching **2,952 total stores** by FY2031E (82% of management's 3,600-store target) with first-year new store productivity moderating gradually from 75% (FY26E) to 70% (FY29E–FY31E).")
    add_bullet_p(doc, "**Comparable Store Sales Normalization:** Anchored on +11% 9M FY26 actuals and +4%–5% Q4 guidance (+9.3% blended FY26E comp), Base Case comps normalize to **+4.0% (FY27E), +3.5% (FY28E), +3.2% (FY29E), +3.0% (FY30E), and +2.8% (FY31E)**—yielding a **6.5% FY26E–FY31E revenue CAGR** ($25.68B to $35.18B).")
    add_bullet_p(doc, "**Gross Margin & SG&A Discipline (GAAP vs. Ex-IEEPA):** Normalized gross margin (excluding FY26E's one-time $253M / +99 bps IEEPA tariff refund) progresses from **28.75% (FY26E)** to **29.20% (FY30E–FY31E)** via scale buying and Randleman NC / Buckeye AZ DC absorption. SG&A leverages modestly from **15.9% (FY26E)** to **15.5% (FY30E–FY31E)** on >3% comps, driving normalized EBIT margins from **12.86% (FY26E)** to **13.70% (FY30E–FY31E)** (matching pre-COVID peak discipline).")
    add_bullet_p(doc, "**Cash Flow, CapEx & Capital Allocation:** CapEx peaks at **4.2% of revenue ($1,079M)** in FY2026E (aligned with management's $1.1B guide) before normalizing to **2.9%–3.0%** by FY2029E–FY2031E. Working capital remains structurally negative/self-funded (~58.0 DIO, ~90% AP/Inventory leverage). Share repurchases continue at $1,275M/yr in FY26E–FY27E (per the $2.55B 2-yr authorization) scaling to $1,650M by FY31E, alongside 7%–8% annual dividend growth and routine cash retirement of maturing Senior Notes ($500M Apr 2026, $241.6M Apr 2027, $133.9M Apr 2030, $497.0M Apr 2031).")

    add_chart(doc, "chart_07_gross_margin_trajectory.png", "Figure 7 — GAAP vs. Normalized (Ex-IEEPA Tariff Refund) Gross Margin",
              "Ross Stores SEC Filings, Q2 FY26 10-Q & Income Statement Tab [ASSUMPTION].")
    add_chart(doc, "chart_08_operating_and_ebitda_margins.png", "Figure 8 — Adjusted Operating (EBIT) & EBITDA Margin Evolution",
              "Income Statement Tab (SBC retained as operating expense) [ASSUMPTION].")
    add_chart(doc, "chart_09_eps_gaap_vs_adjusted.png", "Figure 9 — GAAP vs. Adjusted Diluted EPS Trajectory (FY2021A–FY2031E)",
              "Income Statement Tab (highlighting FY26E $0.60 one-time IEEPA refund) [ASSUMPTION].")

    # Full Extracted Income Statement Table (FY2022A–FY2031E, compact 9 cols: FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY29E, FY31E)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 11, 13]
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value.replace("FY20", "FY").replace("LTM Q3 FY26A", "LTM Q3") for c in is_cols]
    is_rows = [
        ["Net Sales"] + [fmt_n(ws_is.cell(5, c).value, 0) for c in is_cols],
        ["  YoY Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in is_cols],
        ["GAAP Cost of Goods Sold"] + [fmt_n(ws_is.cell(9, c).value, 0) for c in is_cols],
        ["GAAP Gross Profit"] + [fmt_n(ws_is.cell(10, c).value, 0) for c in is_cols],
        ["  Normalized GM (Ex-IEEPA)"] + [fmt_p(ws_is.cell(12, c).value) for c in is_cols],
        ["SG&A Expense"] + [fmt_n(ws_is.cell(13, c).value, 0) for c in is_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_n(ws_is.cell(15, c).value, 0) for c in is_cols],
        ["Adjusted EBIT (Ex-One-Time)"] + [fmt_n(ws_is.cell(18, c).value, 0) for c in is_cols],
        ["  Adjusted EBIT Margin (%)"] + [fmt_p(ws_is.cell(19, c).value) for c in is_cols],
        ["Adjusted EBITDA (SBC Exp.)"] + [fmt_n(ws_is.cell(23, c).value, 0) for c in is_cols],
        ["Net Interest Income/(Exp.)"] + [fmt_n(ws_is.cell(28, c).value, 0) for c in is_cols],
        ["Income Tax Provision"] + [fmt_n(ws_is.cell(30, c).value, 0) for c in is_cols],
        ["GAAP Net Income"] + [fmt_n(ws_is.cell(32, c).value, 0) for c in is_cols],
        ["Adjusted Net Income"] + [fmt_n(ws_is.cell(34, c).value, 0) for c in is_cols],
        ["Diluted Shares (M)"] + [fmt_n(ws_is.cell(36, c).value, 1) for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_c(ws_is.cell(37, c).value, 2) for c in is_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_c(ws_is.cell(38, c).value, 2) for c in is_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, title="Table 2 — Consolidated Income Statement (FY2023A–FY2031E, Base Case)",
                     source="ROST_Financial_Model_2026-11-28.xlsx (Income Statement Tab; D&A and SBC embedded in GAAP COGS/SG&A).",
                     bold_rows=[0, 3, 6, 7, 9, 12, 15], highlight_rows=[16], font_size=7.4)

    add_heading_styled(doc, "3.3 Cash Flow Generation, Working Capital & Fortress Balance Sheet", level=2)
    add_body_p(
        doc,
        "Ross Stores converts earnings into free cash flow at an exceptional rate (~95%–105% of GAAP net income over the cycle). Because vendor trade credit finances roughly 81%–91% of merchandise inventory, store growth requires virtually zero incremental net working capital investment. "
        "We forecast Levered Free Cash Flow expanding from **$2,208M in FY2025A** and **$2,650M in FY2026E** to **$4,016M by FY2031E** (11.4% FCF margin), comfortably self-funding $1.28B–$1.65B of annual share buybacks, $565M–$780M of annual dividends, and full cash retirement of $1.37B in maturing Senior Notes across FY2026E–FY2031E while maintaining $4.8B–$6.8B of unrestricted cash."
    )
    add_chart(doc, "chart_10_fcf_and_conversion.png", "Figure 10 — Operating Cash Flow, CapEx & Levered Free Cash Flow",
              "Cash Flow Statement Tab [ASSUMPTION].")
    add_chart(doc, "chart_11_capital_allocation_returns.png", "Figure 11 — Capital Allocation: Buybacks, Dividends & Debt Paydown vs. FCF",
              "Cash Flow Statement Tab & Q3 FY26 8-K ($2.55B 2-Yr Buyback Program) [ASSUMPTION].")
    add_chart(doc, "chart_12_working_capital_ap_leverage.png", "Figure 12 — Working Capital Efficiency: DIO, DPO & Vendor AP Leverage",
              "Balance Sheet Tab (AP funds ~90% of merchandise inventory).")
    add_chart(doc, "chart_13_balance_sheet_net_cash.png", "Figure 13 — Fortress Net-Cash Balance Sheet & Senior Notes Maturity Schedule",
              "Balance Sheet Tab & FY2025 Form 10-K Note D ($1.3B undrawn 2025 Credit Facility).")

    # Cash Flow & Balance Sheet Summary Table
    cf_rows = [
        ["Cash Flow from Operations (CFO)"] + [fmt_n(ws_cf.cell(16, c).value, 0) for c in is_cols],
        ["Capital Expenditures"] + [fmt_n(ws_cf.cell(18, c).value, 0) for c in is_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_n(ws_cf.cell(33, c).value, 0) for c in is_cols],
        ["  FCF Margin (% of Sales)"] + [fmt_p(ws_cf.cell(34, c).value) for c in is_cols],
        ["Share Repurchases (Incl. Excise)"] + [fmt_n(ws_cf.cell(24, c).value, 0) for c in is_cols],
        ["Dividends Paid"] + [fmt_n(ws_cf.cell(25, c).value, 0) for c in is_cols],
        ["Unrestricted Cash (BS Ending)"] + [fmt_n(ws_bs.cell(6, c).value, 0) for c in is_cols],
        ["Merchandise Inventory"] + [fmt_n(ws_bs.cell(7, c).value, 0) for c in is_cols],
        ["Accounts Payable"] + [fmt_n(ws_bs.cell(16, c).value, 0) for c in is_cols],
        ["Total Gross Financial Debt (Ex-Lease)"] + [fmt_n(ws_bs.cell(37, c).value, 0) for c in is_cols],
        ["Net Cash / (Net Debt)"] + [fmt_n(ws_bs.cell(38, c).value, 0) for c in is_cols],
        ["Total Stockholders' Equity"] + [fmt_n(ws_bs.cell(32, c).value, 0) for c in is_cols],
        ["Balance Sheet Check (A - L - E)"] + [fmt_n(ws_bs.cell(34, c).value, 2) for c in is_cols],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + is_hdrs[1:], cf_rows,
                     title="Table 3 — Cash Flow Statement & Balance Sheet Highlights (Balance Check = 0.00 Every Period)",
                     source="ROST_Financial_Model_2026-11-28.xlsx (Cash Flow Statement & Balance Sheet Tabs; Col 4 = LTM CF / Q3 FY26A BS).",
                     bold_rows=[0, 2, 6, 9, 10, 11], highlight_rows=[2, 10, 12], font_size=7.4)

    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(
        doc,
        "Our model links all three financial statements and the DCF tab to a single workbook scenario switch (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull). "
        "In the **Bear Case (20% probability, $141.79 target)**, macro pressure on lower-to-middle-income shoppers and renewed tariff/freight headwinds compress comparable store sales to +1.5% (below Ross's 3% SG&A leverage hurdle), eroding FY31E EBIT margin to 11.4% (FY26E–31E revenue CAGR 3.5%). "
        "In the **Bull Case (20% probability, $227.32 target)**, CEO Jim Conroy's brand modernization and Northeast/dd's expansion sustain +4.0%–5.5% comps and ~130–152 net store openings/yr, expanding FY31E EBIT margin to 15.5% (8.7% revenue CAGR). "
        "Critically, **ROST's current $224.21 share price sits within 1.4% of our Bull Case target**, creating an unfavorable 1:26 upside-to-downside ratio."
    )
    add_chart(doc, "chart_14_scenario_comparison_rev_ebit.png", "Figure 14 — Bear / Base / Bull Operating Trajectories (FY2025A–FY2031E)",
              "Scenarios Tab [ASSUMPTION].")

    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "20%", fmt_p(ws_val["C23"].value), fmt_p(ws_val["D23"].value), fmt_c(ws_val["E23"].value, 2), fmt_c(ws_val["F23"].value, 2), fmt_c(ws_val["G23"].value, 2)],
        ["Base Case (Case = 2)", "60%", fmt_p(ws_val["C24"].value), fmt_p(ws_val["D24"].value), fmt_c(ws_val["E24"].value, 2), fmt_c(ws_val["F24"].value, 2), fmt_c(ws_val["G24"].value, 2)],
        ["Bull Case (Case = 3)", "20%", fmt_p(ws_val["C25"].value), fmt_p(ws_val["D25"].value), fmt_c(ws_val["E25"].value, 2), fmt_c(ws_val["F25"].value, 2), fmt_c(ws_val["G25"].value, 2)],
        ["Probability-Weighted Expected Value", "100%", fmt_p(ws_val["C26"].value), fmt_p(ws_val["D26"].value), fmt_c(ws_val["E26"].value, 2), fmt_c(ws_val["F26"].value, 2), fmt_c(ws_val["G26"].value, 2)],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "FY26–31 Rev CAGR", "FY31E EBIT Mgn", "DCF Perp. ($)", "Blended PT ($)", "Wt. Contrib ($)"],
                     sc_tbl_rows, title="Table 4 — Bear / Base / Bull Scenario Valuation Reconciliation",
                     source="ROST_Financial_Model_2026-11-28.xlsx (Valuation Summary & Scenarios Tabs; verified across Case=1, 2, 3).",
                     bold_rows=[1], highlight_rows=[3], font_size=8.2)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (WACC, DCF, COMPS, FOOTBALL FIELD, CATALYSTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. VALUATION ANALYSIS & INVESTMENT RATING", level=1)

    t3_raw = TASK3_PATH.read_text(encoding="utf-8")
    t3_splits = re.split(r"(?=^## \d+\.\s+)", t3_raw, flags=re.MULTILINE)
    t3_chart_hooks = {
        "3. DISCOUNTED CASH FLOW (DCF) VALUATION": [
            ("chart_29_dcf_ev_equity_bridge.png", "Figure 29 — DCF Enterprise-to-Equity Valuation Bridge (Base Case)",
             "DCF Tab (WACC 9.12%, g 2.75%, 318.256M diluted shares, Q3 FY26A balance sheet)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF Perpetuity 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)",
             "DCF Tab live SUMPRODUCT sensitivity matrix (Center Base: $165.72 vs. Current $224.21)."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS (Comparable Companies Tab)": [
            ("chart_17_peer_multiples_comparison.png", "Figure 17 — Off-Price & Value Retail Peer Multiples (Clean EV/NTM EBITDA & NTM P/E)",
             "Comparable Companies Tab (Market data as of 2026-11-27; ROST forward multiples on FY27E Model)."),
        ],
        "1. EXECUTIVE VALUATION SUMMARY & INVESTMENT CALL": [
            ("chart_32_valuation_football_field.png", "Figure 32 — Ross Stores (ROST) Valuation Football Field",
             "Valuation Summary Tab (65% DCF / 35% Trading Comps; Target $188.00 vs. Current $224.21)."),
        ],
    }
    for chunk in t3_splits:
        if re.match(r"^## \d+\.\s+", chunk.strip()):
            # Normalize backticks in heading hook matching
            clean_chunk = chunk.replace("`Comparable Companies`", "Comparable Companies")
            render_md_section(doc, clean_chunk, heading_level_offset=2, chart_hooks=t3_chart_hooks)

    # =========================================================================
    # APPENDICES (A: EXTENDED TABLES, B: DATA SOURCES WITH HYPERLINKS, C: DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: EXTENDED OPERATING & DEBT SCHEDULES", level=1)

    # Regional Store Footprint Table from Revenue Model
    geo_tbl = []
    for r in range(43, 50):
        geo_tbl.append([
            ws_rev.cell(r, 1).value,
            f"{int(ws_rev.cell(r, 2).value):,}",
            f"{int(ws_rev.cell(r, 3).value):,}",
            fmt_p(ws_rev.cell(r, 4).value),
            f"+{int(ws_rev.cell(r, 5).value)}",
        ])
    add_styled_table(doc, ["Geographic Region / Key State", "FY2024A Stores", "FY2025A Stores", "% of FY25 Fleet", "YoY Change"],
                     geo_tbl, title="Table A1 — Ross Stores Geographic Store Distribution (100% U.S. & U.S. Territories)",
                     source="Ross Stores FY2025 Form 10-K Item 2 (filed 2026-03-31). Fleet reached 2,377 stores at Q3 FY2026.",
                     highlight_rows=[6], font_size=8.2)

    # Senior Notes Debt Schedule Table (Note D, FY25 10-K + Q3 FY26 8-K)
    debt_rows = [
        ["0.875% Senior Notes due April 2026", "0.875%", "$500.0M", "$0.0M (Retired Apr 2026)", "Paid at maturity in Q1 FY2026"],
        ["4.700% Senior Notes due April 2027", "4.700%", "$241.8M", "$241.6M (Current)", "Due FY2027; modeled as cash retirement"],
        ["4.800% Senior Notes due April 2030", "4.800%", "$133.9M", "$133.1M (Long-Term)", "Due FY2030; modeled as cash retirement"],
        ["1.875% Senior Notes due April 2031", "1.875%", "$500.0M", "$497.0M (Long-Term)", "Due FY2031; lowest-coupon long tranche"],
        ["5.450% Senior Notes due April 2050", "5.450%", "$149.3M", "$146.5M (Long-Term)", "Long-duration 2050 maturity"],
        ["2025 Revolving Credit Facility (Due June 2030)", "SOFR+Spread", "$1,300.0M Cap.", "$0.0M Drawn", "100% available; $300M LC sublimit"],
        ["Total Financial Debt (Ex-ASC 842 Leases)", "3.44% Wt Avg", "$1,025.0M Rem.", "$1,018.8M Carrying", "vs. $4,180.0M Unrestricted Cash (+$3.16B Net Cash)"],
    ]
    add_styled_table(doc, ["Debt Instrument", "Coupon", "Face Principal", "Q3 FY26A Carrying", "Status / Notes"],
                     debt_rows, title="Table A2 — Senior Notes Maturity Profile & Liquidity Schedule (Ex-ASC 842 Operating Leases)",
                     source="Ross Stores FY2025 Form 10-K Note D (2026-03-31) & Q3 FY2026 Form 8-K (2026-11-19).",
                     highlight_rows=[6], right_align_from=99, font_size=8.0)

    # Appendix B: Data Sources & References (Clickable External Hyperlinks!)
    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Ross Stores, Inc. FY2025 Form 10-K (Fiscal Year Ended January 31, 2026; filed 2026-03-31)",
         "https://www.sec.gov/Archives/edgar/data/745732/000074573226000006/rost-20260131.htm"),
        ("Ross Stores, Inc. Q2 FY2026 Form 10-Q (IEEPA Tariff Refund Disclosure; filed 2026-09-01)",
         "https://www.sec.gov/Archives/edgar/data/745732/000074573226000041/rost-20260801.htm"),
        ("Ross Stores, Inc. Q3 FY2026 Earnings Release (Form 8-K Exhibit 99.1; filed 2026-11-19)",
         "https://investors.rossstores.com/news-releases/news-release-details/ross-stores-reports-strong-third-quarter-sales-and-earnings"),
        ("Ross Stores, Inc. Q3 FY2026 Earnings Call Transcript (The Motley Fool; published 2026-11-20)",
         "https://www.fool.com/earnings/call-transcripts/2026/11/20/ross-rost-q3-2026-earnings-call-transcript/"),
        ("Ross Stores, Inc. 2026 Definitive Proxy Statement (Form DEF 14A; filed 2026-04-07)",
         "https://www.sec.gov/Archives/edgar/data/745732/000074573226000013/rost-20260406.htm"),
        ("SEC EDGAR XBRL Company Facts API — Ross Stores, Inc. (CIK 0000745732; accessed 2026-11-28)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000745732.json"),
        ("Verified Market Research — Off-Price Retail Market Report (2025–2033; September 2026)",
         "https://www.verifiedmarketresearch.com/product/off-price-retail-market/"),
        ("Orange County Business Journal — Jim Conroy Executive Profile (2025-01-13)",
         "https://www.ocbj.com/oc-homepage/jim-conroy-striking-retail-gold-in-an-internet-age/"),
        ("Burlington Stores, Inc. FY2025 Form 10-K (Peer Benchmark; filed March 2026)",
         "https://www.sec.gov/Archives/edgar/data/1579298/000119312526116001/burl-20260131.htm"),
        ("Vertical IQ / USFIA 2026 Apparel Sourcing & Cotton Incorporated November 2026 Updates",
         "https://verticaliq.com/product/apparel-wholesalers/"),
    ]
    for idx_s, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3)
        r_num = p.add_run(f"{idx_s}. {label}: ")
        r_num.font.name = "Calibri"; r_num.font.size = Pt(8.8); r_num.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    add_body_p(
        doc,
        "**DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY:** This equity research initiation report, accompanying financial model "
        "(ROST_Financial_Model_2026-11-28.xlsx), and all associated exhibits are staged strictly as an internal working draft for human analyst review and verification. "
        "This document has not been approved by supervisory research personnel and must NOT be distributed externally, published, or relied upon for trading decisions without independent human verification."
    )
    add_body_p(
        doc,
        "**NOT INVESTMENT ADVICE OR SOLICITATION:** The information, estimates, target prices, and ratings contained herein are provided solely for internal informational and analytical purposes and do not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security. "
        "Past performance is not indicative of future results. Investing in equity securities involves substantial risk, including the possible loss of principal."
    )
    add_body_p(
        doc,
        "**METHODOLOGY, ASSUMPTIONS & GAAP/NON-GAAP DISCLOSURE:** All historical financial figures are sourced from Ross Stores, Inc.'s public SEC filings (FY2025 Form 10-K, Q2 FY2026 Form 10-Q, Q3 FY2026 Form 8-K, 2026 DEF 14A) and verified market feeds (Yahoo Finance as of 2026-11-27). "
        "All forward projections, operating assumptions, WACC inputs, and valuation multiples are analyst estimates tagged [ASSUMPTION]; unverified items (such as undisclosed executive university credentials) are explicitly labeled [UNSOURCED]. "
        "GAAP and Non-GAAP / Adjusted metrics (specifically separating the one-time $253M / $0.60 per share Q2 FY2026 IEEPA tariff refund and retaining Stock-Based Compensation as a real economic expense in EBITDA and Unlevered Free Cash Flow) are reconciled transparently throughout the report and workbook. "
        "Rating definitions follow standardized 12-month expected total return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."
    )
    sign_rows = [
        ["Lead Analyst:", "[ANALYST NAME — REVIEW REQUIRED]", "Supervisory Review:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Completion Date:", "2026-11-28", "Sign-Off Date:", "[DATE]"],
    ]
    add_styled_table(doc, ["Internal Review & Sign-Off Block", "", "", ""], sign_rows, right_align_from=99, font_size=8.5)

    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
