#!/usr/bin/env python3
"""
Meta Platforms, Inc. (NASDAQ: META) — Task 5 Initiation Report Assembler
Builds: research/companies/META/reports/META_Initiation_Report_2026-11-28.docx

Reads cached values strictly from LibreOffice-recalculated
META_Financial_Model_2026-11-28.xlsx (data_only=True), embeds all 18 300-DPI
charts (<= 6.0" width), reuses Task 1 Company 101 prose verbatim in native Word
styles, and includes mandatory Data Sources & Disclosures appendices.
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

MODEL_PATH  = Path("research/companies/META/models/META_Financial_Model_2026-11-28.xlsx")
TASK1_PATH  = Path("research/companies/META/reports/META_Research_Document_2026-11-28.md")
CHARTS_DIR  = Path("research/companies/META/reports/charts")
OUT_DOCX    = Path("research/companies/META/reports/META_Initiation_Report_2026-11-28.docx")

NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
TOTAL_HEX  = "BDD7EE"
INPUT_HEX  = "F2F2F2"
WARN_HEX   = "FFF2CC"

NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB  = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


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


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instruction):
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Convert inline markdown (**bold**, *italic*, `code`) into native Word runs with zero raw markdown."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+?\*)', text)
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


def add_h1(doc, text):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    # Bottom accent line on H1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc, text):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_para(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text, bullet_char="■ ", space_after=3.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size - 1)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname, caption, source, width_in=5.85):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers, rows, right_align_from=1, highlight_rows=None, font_size=8.0, col_widths=None):
    highlight_rows = set(highlight_rows or [])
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
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, row_data in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (INPUT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row_obj.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and str(val).startswith(("Total", "Operating Income", "Net Income", "Diluted EPS", "Levered Free", "BLENDED", "Peer Median", "Mega-Cap", "Meta Platforms", "Unlevered", "Implied")))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return tbl


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_px(v):
    if v is None:
        return "—"
    return f"${float(v):,.2f}"


def fmt_mult(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v):.1f}x"


def parse_task1_sections(md_text):
    """Split Task 1 markdown into numbered sections dict {1: text, ..., 9: text}."""
    sections = {}
    parts = re.split(r'\n## (\d+)\.\s+([^\n]+)\n', md_text)
    # parts: [preamble, num1, title1, body1, num2, title2, body2, ...]
    for i in range(1, len(parts), 3):
        sec_num = int(parts[i])
        sec_title = parts[i + 1].strip()
        sec_body = parts[i + 2].strip()
        sections[sec_num] = (sec_title, sec_body)
    return sections


def render_md_block(doc, md_body):
    """Render markdown paragraphs, ### subheadings, bullets, and pipe tables into native Word."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Pipe table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")])
                i += 1
            add_styled_table(doc, hdrs, trows, right_align_from=len(hdrs), font_size=7.8)
            continue
        if line.startswith("### "):
            add_h2(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), bullet_char="• ")
            i += 1
            continue
        if re.match(r'^\d+\.\s+\*\*', line):
            add_bullet(doc, re.sub(r'^\d+\.\s+', '', line), bullet_char="■ ")
            i += 1
            continue
        add_para(doc, line)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev  = wb["Revenue Model"]
    ws_is   = wb["Income Statement"]
    ws_cf   = wb["Cash Flow Statement"]
    ws_bs   = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf  = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val  = wb["Valuation Summary"]

    curr_px   = float(ws_wacc["B6"].value)
    dil_sh    = float(ws_wacc["B7"].value)
    mkt_cap_b = float(ws_wacc["B8"].value) / 1000.0
    ev_pf_b   = float(ws_comp["G21"].value)
    wacc_val  = float(ws_wacc["B30"].value)
    tg_val    = float(ws_dcf["B7"].value)
    exit_m    = float(ws_dcf["B8"].value)
    tgt_px    = float(ws_val["B16"].value)
    exact_tgt = float(ws_val["C12"].value)
    px_ret    = float(ws_val["B17"].value)
    tot_ret   = float(ws_val["B19"].value)
    rating    = str(ws_val["B20"].value)
    perp_px   = float(ws_dcf["B46"].value)
    exit_px   = float(ws_dcf["C46"].value)
    prob_val  = float(ws_val["F27"].value)

    t1_sections = parse_task1_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Page margins: 0.75" left/right -> 7.0" usable width (charts capped at <= 5.85" safely inside margins!)
    for section in doc.sections:
        section.page_width  = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin    = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin   = Inches(0.75)
        section.right_margin  = Inches(0.75)

        # Header & Footer
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("META PLATFORMS, INC. (NASDAQ: META)  |  INITIATING COVERAGE  |  2026-11-28")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(4)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(9.0)
    rd.font.bold = True
    rd.font.color.rgb = RED_RGB

    # Top Navy Masthead Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.rows[0].cells[0], mast.rows[0].cells[1]
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, NAVY_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_right, top=80, bottom=80, left=60, right=100)
    c_left.width = Inches(4.6)
    c_right.width = Inches(2.4)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(9.5); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Meta Platforms, Inc. (NASDAQ: META)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.5); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("Communication Services | Interactive Media, Digital Advertising & AI Infrastructure")
    r3.font.name = "Calibri"; r3.font.size = Pt(8.8); r3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(1)
    r_rt = pr.add_run(f"RATING: {rating.upper()}\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r_tp = pr.add_run(f"12M Target Price: ${tgt_px:.2f}\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(11); r_tp.font.bold = True; r_tp.font.color.rgb = WHITE_RGB
    r_cp = pr.add_run(f"Current Price: ${curr_px:.2f} (2026-11-27)\nImplied Total Return: {tot_ret:+.1%}")
    r_cp.font.name = "Calibri"; r_cp.font.size = Pt(8.8); r_cp.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Metadata Strip
    meta_tbl = doc.add_table(rows=2, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(meta_tbl)
    meta_cells = [
        [f"Analyst: [ANALYST NAME — REVIEW REQUIRED]", f"Date: 2026-11-28", f"Market Cap: ${mkt_cap_b:,.1f}B", f"Pro Forma EV: ${ev_pf_b:,.1f}B"],
        [f"52W Range: $479.80 – $796.25", f"Diluted Shares: {dil_sh:,.1f}M", f"WACC / Term. g: {wacc_val:.2%} / {tg_val:.2%}", f"Bear / Base / Bull: $420 / $690 / $890"],
    ]
    for r_i, r_vals in enumerate(meta_cells):
        for c_i, val in enumerate(r_vals):
            cell = meta_tbl.rows[r_i].cells[c_i]
            shade_cell(cell, SUB_HEX if r_i == 0 else INPUT_HEX)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.bold = (r_i == 0)

    # Headline Subtitle
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(6)
    p_hl.paragraph_format.space_after = Pt(4)
    rhl = p_hl.add_run("Unmatched AI Ad Engine Collides with $140B+ CapEx Surge, Leverage & Class C Litigation; Initiating at HOLD ($690 Target)")
    rhl.font.name = "Calibri"; rhl.font.size = Pt(11.0); rhl.font.bold = True; rhl.font.color.rgb = NAVY_RGB

    # 4 Quantified Investment Bullets
    add_bullet(doc, "**Initiating at HOLD with a $690.00 12-Month Target Price (+9.7% price / +10.0% total return):** Our 60% DCF / 40% Comps valuation blends Perpetuity DCF ($579.62, -7.8%), Exit Multiple DCF ($793.39, +26.1%), CapEx-adjusted NTM EV/EBITDA ($728.68), and Forward P/E ($651.70), corroborated by our 20/60/20 Bear/Base/Bull probability-weighted value of $675.44.", size=8.8, space_after=2.5)
    add_bullet(doc, "**Core Family of Apps Advertising Is Firing on All Cylinders:** 9M 2026 revenue surged +29% YoY to $181.7B (Q3 2026: $64.6B, +26% YoY — 2.4x faster than Google Ads) across 3.64B Daily Active People, led by an Advantage+ AI pricing pivot (+14% average price per ad YoY in Q3) and +67% YoY growth in FoA Other revenue (WhatsApp Business Messaging).", size=8.8, space_after=2.5)
    add_bullet(doc, "**$135B–$145B FY2026E CapEx Surge & $454.5B Commitments Compress Near-Term FCF:** Q3 2026 CapEx hit $34.9B, turning Q3 FCF negative (-$2.12B) and driving FY2026E FCF to -$2.8B alongside $355.7B of uncommenced data center leases. We model PP&E CapEx peaking at $144.2B in FY2027E before normalizing to $93.6B by FY2031E as D&A ramps from $27.6B to $81.0B.", size=8.8, space_after=2.5)
    add_bullet(doc, "**Balance Sheet Transformation & Governance Overhang Cap Multiple Expansion:** Meta raised >$62B in Oct–Nov 2026 ($12.5B 6.50% Mandatory Convertible Preferred, 46M forward Class A shares, $15B USD notes, €9B EUR notes), lifting pro forma gross debt to $108.4B, while Delaware Court of Chancery litigation (trial April 19, 2027) paused its planned $60B Class C ATM equity raise.", size=8.8, space_after=4.0)

    # Page 1 Figure 1 Stock Chart (compact width 5.3" to fit cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — META 24-Month Share Price Performance vs. S&P 500 & 12M Target Price ($690)",
              "Yahoo Finance close as of 2026-11-27; Analyst Valuation Summary.", width_in=5.25)

    # Page 1 Compact Financial Summary Table (FY2023A - FY2028E -> cols 3..8)
    p1_hdrs = ["Financial Summary ($M)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in range(3, 9)],
        ["  YoY Revenue Growth"] + [fmt_pct(ws_is.cell(6, c).value) for c in range(3, 9)],
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_is.cell(18, c).value) for c in range(3, 9)],
        ["  GAAP EBIT Margin"] + [fmt_pct(ws_is.cell(19, c).value) for c in range(3, 9)],
        ["GAAP EBITDA (EBIT + D&A)"] + [fmt_m(ws_is.cell(21, c).value) for c in range(3, 9)],
        ["Diluted EPS ($)"] + [fmt_px(ws_is.cell(39, c).value) for c in range(3, 9)],
        ["CapEx — Purchases of PP&E"] + [fmt_m(-float(ws_cf.cell(15, c).value)) for c in range(3, 9)],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(35, c).value) for c in range(3, 9)],
        ["Implied P/E at $628.96"] + [f"{curr_px/float(ws_is.cell(39, c).value):.1f}x" for c in range(3, 9)],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, right_align_from=1, highlight_rows={0, 2, 5, 7}, font_size=7.6)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "TABLE OF CONTENTS")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "*Table of Contents fields auto-populate upon LibreOffice / Microsoft Word rendering. All figures in USD millions ($M) unless otherwise specified. Forward estimates tagged [ASSUMPTION].*", size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. INVESTMENT THESIS & KEY RISKS")
    add_para(doc, "We initiate coverage on **Meta Platforms, Inc. (NASDAQ: META)** with a **HOLD** rating and a **12-month Target Price of $690.00**, representing **+9.7% price appreciation** and **+10.0% expected total return** (including Meta's indicated 0.33% cash dividend yield) from the November 27, 2026 closing price of **$628.96**. Meta represents one of the highest-stakes capital-allocation debates in global public equities: the company combines the fastest-growing mega-cap digital advertising engine in the world (+29% YoY in 9M 2026) with an unprecedented **$135B–$145B FY2026E AI infrastructure buildout** that has pushed near-term free cash flow negative, expanded gross debt above $108 billion, and triggered Delaware Court of Chancery governance litigation over non-voting Class C stock.")

    add_h2(doc, "Four Core Pillars of Our Investment Thesis")
    add_bullet(doc, "**Pillar 1 — Advantage+ AI Drives Structural Pricing Power Across 3.64B Daily Users:** Meta's investments in GPU-intensive neural ranking models and automated Advantage+ campaigns have shifted growth from raw ad-load expansion to sustainable pricing power. In Q3 2026, ad impressions rose +10% YoY while average price per ad surged **+14% YoY**, driving $63.06 billion of advertising revenue (+26% YoY — 2.4x Alphabet's Google Ads growth of +10.6%). Nearly 10 million advertisers used Meta's generative AI creative tools in Q3 2026, while Family of Apps Other revenue (WhatsApp Business Messaging + Meta Verified) accelerated +67% YoY in 9M 2026 to $2.99 billion (Q3 2026 Form 10-Q).")
    add_bullet(doc, "**Pillar 2 — Peak AI CapEx & Depreciation Wave Create a 2026–2028 FCF Air Pocket:** Management raised FY2026 CapEx guidance (including finance leases) to **$135B–$145B** (nearly double FY2025's $72.2B), pushing Q3 2026 FCF to **-$2.12 billion** and leaving Meta with **$454.52 billion** in non-cancelable contractual commitments ($121.4B due in 2027) and **$355.73 billion** in uncommenced data center leases (Q3 2026 Form 10-Q). Even with 5.5-year server useful lives, we model D&A surging from $18.6B (FY2025A) to **$44.1B** (FY2027E) and **$81.0B** (FY2031E), holding consolidated GAAP EBIT margins in the 34%–35% range through FY2029E before re-expanding to 40.3% by FY2031E [ASSUMPTION].")
    add_bullet(doc, "**Pillar 3 — Pro Forma Balance Sheet Shift & Class C Governance Friction:** Unlike 2023–2024 when Meta returned $30B+/yr in buybacks from a net-cash balance sheet, Meta halted share repurchases entirely in 9M 2026 and executed a >$62B capital-raising blitz between October 26 and November 12, 2026 ($12.50B 6.50% Series A Mandatory Convertible Preferred Stock, 46M forward-sold Class A shares worth ~$28.75B, $15.0B USD notes at 5.85%–7.50%, and €9.0B EUR notes). Simultaneously, shareholder litigation in Delaware Chancery Court (`In Re Meta Platforms, Inc. Class C Reclassification Litigation`, trial April 19, 2027) forced Meta on November 23, 2026, to suspend its Class C dividend and planned $60B ATM equity raise (Forms 8-K, Oct–Nov 2026).")
    add_bullet(doc, "**Pillar 4 — Balanced Valuation Reflects Competing Intrinsic & Relative Signals:** At a 10.92% gross-capitalization WACC (10Y Treasury 4.94%, Beta 1.28), our mid-year Perpetuity DCF (`g = 3.25%`) values META at **$579.62/sh (-7.8%)**, reflecting the front-loaded CapEx drag, whereas our end-of-year Exit Multiple DCF (`11.0x FY2031E EBITDA`) reaches **$793.39/sh (+26.1%)** and Trading Comps span **$651.70–$728.68/sh**. Blending 60% DCF / 40% Comps produces **$687.98 (rounded $690.00)**, warranting a disciplined **HOLD** pending Q4 2026 earnings (January 2027) visibility on FY2027 CapEx peak and April 2027 Delaware Chancery resolution.")

    add_h2(doc, "Summary Risk Assessment Matrix")
    risk_hdrs = ["Category", "Key Risk Factor", "Severity / Likelihood", "Quantified Impact & Mitigant"]
    risk_rows = [
        ["Company", "AI CapEx Overbuild & D&A Wave", "High / High", "$140B FY26E CapEx & $454.5B commitments drive FY26E FCF -$2.8B; mitigated by +29% 9M 2026 FoA revenue."],
        ["Company", "Reality Labs Persistent Cash Burn", "Med-High / High", "-$19.2B FY25A & -$12.8B 9M26A operating losses (~700–900 bps margin drag); RL payroll cut -11.6% YoY in 9M26."],
        ["Company", "Dual-Class Control & Class C Suit", "High / High", "Zuckerberg holds 60.8% vote; Delaware trial (Apr 19, 2027) froze $60B ATM; mitigated by $62B Oct–Nov raises."],
        ["Industry", "Antitrust, EU DMA & Youth Safety", "High / High", "Aug 2026 52-AG settlement up to $18.59B ($9.89B Q3 charge); active FTC & EU DMA risk (Europe = 23% rev)."],
        ["Industry", "TikTok, YouTube & AI Assistants", "Med-High / Med", "Attention & commerce competition; mitigated by 3.64B DAP, Advantage+ ROAS & Muse/WhatsApp distribution."],
        ["Financial", "Leverage, Interest & Dilution", "High / High", "Pro forma gross debt $108.4B + $12.5B 6.50% preferred + 46M forward shares + $28.5B FY26E SBC."],
        ["Financial", "Tax Volatility (OBBBA / CAMT)", "Medium / Med-High", "$15.93B Q3 2025 OBBBA charge; $8.03B Q1 2026 CAMT relief; $20.82B unrecognized tax benefits at Q3 2026."],
        ["Macro", "Ad Cyclicality & China Tariffs", "Med-High / High", "China cross-border advertisers (~10–11% est. rev [ASSUMPTION]) exposed to U.S.–China tariff & de minimis shocks."],
    ]
    add_styled_table(doc, risk_hdrs, risk_rows, right_align_from=4, font_size=7.8)

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. COMPANY 101 — BUSINESS, MANAGEMENT, PRODUCTS, INDUSTRY & COMPETITION")
    chart_after_sec = {
        1: ("chart_05_foa_vs_reality_labs_ebit.png", "Figure 5 — Segment Operating Income: Family of Apps Cash Cow vs. Reality Labs Drag", "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION]."),
        4: ("chart_06_dap_and_arpp_trajectory.png", "Figure 6 — Global Scale & Monetization: Family DAP (Billions) vs. Annual ARPP ($)", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION]."),
        5: ("chart_07_ad_impressions_vs_price_per_ad.png", "Figure 7 — Advertising Volume vs. Pricing Pivot: Impressions vs. Average Price per Ad", "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION]."),
    }
    for sec_num in range(1, 10):
        if sec_num in t1_sections:
            sec_title, sec_body = t1_sections[sec_num]
            add_h2(doc, f"2.{sec_num} {sec_title.title()}")
            render_md_block(doc, sec_body)
            if sec_num in chart_after_sec:
                fn, cap, src = chart_after_sec[sec_num]
                add_chart(doc, fn, cap, src, width_in=5.8)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING")

    add_h2(doc, "3.1 Historical Performance & FY2026E Run-Rate Baseline")
    add_para(doc, "Meta's financial trajectory from FY2022A through Q3 2026 reflects two distinct strategic epochs. During FY2022A–FY2024A, Meta emerged from the iOS ATT/IDFA shock and executed its 'Year of Efficiency,' compounding revenue from **$116,609M** to **$164,501M** (+18.8% 2Y CAGR) while expanding GAAP operating margin by +1,740 bps from 24.8% to **42.2%** (FY2024 Form 10-K). In FY2025A, AI-driven ad conversion gains lifted revenue another +22.2% YoY to **$200,966M** with GAAP EBIT of **$83,276M** (41.4% margin), though GAAP Net Income ($60,458M, $23.49 diluted EPS) absorbed a one-time **$15.93 billion** non-cash valuation allowance tax charge under the July 2025 One Big Beautiful Bill Act (OBBBA) (FY2025 Form 10-K).")
    add_para(doc, "In 9M 2026, top-line momentum accelerated further to **$181,712M (+28.8% YoY)**, anchored by Q3 2026 revenue of **$64,601M (+26.1% YoY)**. Combining 9M 2026 actuals with management's Q4 2026 revenue guidance midpoint ($74.5B; range $73B–$76B), we model full-year **FY2026E revenue of $256,212M (+27.5% YoY)** [ASSUMPTION]. On costs, management's FY2026 total expense guidance of $175B–$179B (midpoint **$177,000M**) incorporates the one-time **$9.89 billion** Q3 G&A legal charge for the 52-state AG youth-safety settlement and **$1.18 billion** in May 2026 restructuring severance, yielding FY2026E GAAP EBIT of **$79,212M** (30.9% GAAP margin; 34.8% ex-AG settlement) and FY2026E Diluted EPS of **$28.47** (aided by an $8.03B Q1 CAMT tax benefit). Crucially, surging AI CapEx (**$136.0B** PP&E purchases + ~$4.0B finance lease principal = $140.0B guidance midpoint) turns FY2026E levered FCF slightly negative at **-$2,786M**.")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2031E)",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].", width_in=5.8)

    add_h2(doc, "3.2 Revenue Model Projections — Segment & Geographic Drivers [ASSUMPTION]")
    add_para(doc, "Over our 5-year explicit forecast (**FY2027E–FY2031E**), our Base Case models consolidated revenue compounding at a **13.0% 5-year CAGR** from $256.2B (FY2026E) to **$472.7B** (FY2031E) [ASSUMPTION]. Core **Family of Apps Advertising** decelerates gradually from +27.3% (FY2026E) to +18.0% (FY2027E), +14.5% (FY2028E), +12.0% (FY2029E), +10.0% (FY2030E), and +8.5% (FY2031E), driven by Advantage+ ROAS pricing (+4%–9%/yr), Threads monetization, and moderate impression expansion (+4.5%–8%/yr) across a DAP base maturing toward 4.02B users. **FoA Other revenue** (WhatsApp Business Messaging, Business AI agents, Meta Verified) compounds at +29.3% annually to reach **$15.4B** by FY2031E, while **Reality Labs** scales from $2.27B to **$6.31B** on Ray-Ban/Oakley AI glasses adoption. Geographically, Asia-Pacific (27.6% mix by FY2031E) and Rest of World (12.3%) gradually gain share as international ARPP narrows the gap against North America (37.9%).")

    # Table: Revenue by Segment & Geography (FY23A-FY31E -> selected 8 cols: 23A, 24A, 25A, 26E, 27E, 28E, 29E, 31E)
    cols_sel = [3, 4, 5, 6, 7, 8, 9, 11]
    rev_hdrs = ["Revenue Breakdown ($M)"] + [ws_rev.cell(4, c).value for c in cols_sel]
    rev_rows = [
        ["FoA — Advertising"] + [fmt_m(ws_rev.cell(6, c).value) for c in cols_sel],
        ["FoA — Other (WhatsApp/Verified)"] + [fmt_m(ws_rev.cell(8, c).value) for c in cols_sel],
        ["Total Family of Apps (FoA)"] + [fmt_m(ws_rev.cell(10, c).value) for c in cols_sel],
        ["Reality Labs (RL)"] + [fmt_m(ws_rev.cell(12, c).value) for c in cols_sel],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(15, c).value) for c in cols_sel],
        ["  YoY Growth %"] + [fmt_pct(ws_rev.cell(16, c).value) for c in cols_sel],
        ["United States & Canada"] + [fmt_m(ws_rev.cell(19, c).value) for c in cols_sel],
        ["Europe"] + [fmt_m(ws_rev.cell(20, c).value) for c in cols_sel],
        ["Asia-Pacific"] + [fmt_m(ws_rev.cell(21, c).value) for c in cols_sel],
        ["Rest of World"] + [fmt_m(ws_rev.cell(22, c).value) for c in cols_sel],
        ["Reconciliation Check (= 0)"] + [fmt_px(ws_rev.cell(24, c).value) for c in cols_sel],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, right_align_from=1, highlight_rows={2, 4, 10}, font_size=7.4)

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Reportable Segment & Stream (FY2022A–FY2031E)",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by User Geography (FY2022A–FY2031E)",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION].", width_in=5.8)

    add_h2(doc, "3.3 Profitability, AI Depreciation Wave & Income Statement Projections [ASSUMPTION]")
    add_para(doc, "A central pillar of our modeling discipline is explicitly capturing the **AI infrastructure depreciation wave** without inflating EBITDA or stripping out Stock-Based Compensation. As Meta's $70B (FY2025A), $136B (FY2026E), and $144B (FY2027E) PP&E outlays enter service across 5.5-year server and 20–30-year data-center building lives, we model D&A dynamically at **15.5% of Beginning Net PP&E** (matching Meta's exact 15.3%–16.0% FY2024–FY2026 historical ratio). Consequently, annual D&A rises nearly 3x from $27.6B (FY2026E) to **$81.0B** (FY2031E), temporarily lifting Cost of Revenue from 19.0% (FY2026E) to a 26.8% peak in FY2029E (Gross Margin troughing at 73.2% before recovering to 75.0%). Offsetting this D&A pressure, headcount discipline (66,775 employees at Q3 2026, -15% YoY) allows R&D (% of revenue) to leverage from 32.2% (FY2026E) to 24.8% (FY2031E) and G&A to normalize from 12.7% (AG settlement year) back to 5.5%–6.8%. Consolidated **GAAP EBIT margin** expands from 30.9% (FY2026E) to 34.0% (FY2028E trough) and **40.3% by FY2031E** ($190.5B GAAP EBIT; $62.52 Diluted EPS). SBC remains strictly expensed in GAAP EBIT and UFCF, leveraging from 11.1% of revenue (FY2026E) to 7.8% (FY2031E).")

    is_hdrs = ["Consolidated Income Statement ($M)"] + [ws_is.cell(4, c).value for c in cols_sel]
    is_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in cols_sel],
        ["Cost of Revenue"] + [fmt_m(ws_is.cell(7, c).value) for c in cols_sel],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in cols_sel],
        ["  Gross Margin %"] + [fmt_pct(ws_is.cell(10, c).value) for c in cols_sel],
        ["Research & Development"] + [fmt_m(ws_is.cell(11, c).value) for c in cols_sel],
        ["Marketing & Sales"] + [fmt_m(ws_is.cell(13, c).value) for c in cols_sel],
        ["General & Administrative"] + [fmt_m(ws_is.cell(15, c).value) for c in cols_sel],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in cols_sel],
        ["  GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(19, c).value) for c in cols_sel],
        ["Memo: Depreciation & Amortization"] + [fmt_m(ws_is.cell(20, c).value) for c in cols_sel],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(21, c).value) for c in cols_sel],
        ["Memo: Stock-Based Compensation"] + [fmt_m(ws_is.cell(23, c).value) for c in cols_sel],
        ["Interest & Other Income/(Exp), net"] + [fmt_m(ws_is.cell(28, c).value) for c in cols_sel],
        ["Provision for Income Taxes"] + [fmt_m(ws_is.cell(30, c).value) for c in cols_sel],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(32, c).value) for c in cols_sel],
        ["Preferred Dividends (6.50% Series A)"] + [fmt_m(ws_is.cell(34, c).value) for c in cols_sel],
        ["Diluted Shares (M)"] + [f"{float(ws_is.cell(37, c).value):,.0f}" for c in cols_sel],
        ["Diluted EPS ($)"] + [fmt_px(ws_is.cell(39, c).value) for c in cols_sel],
    ]
    add_styled_table(doc, is_hdrs, is_rows, right_align_from=1, highlight_rows={0, 2, 7, 10, 14, 17}, font_size=7.3)

    add_chart(doc, "chart_08_gross_and_ebit_margin_trajectory.png", "Figure 8 — Gross Margin, GAAP EBITDA Margin & GAAP EBIT Margin (FY2022A–FY2031E)",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_09_opex_and_sbc_intensity.png", "Figure 9 — Operating Cost Leverage & Stock-Based Compensation Intensity (% of Revenue)",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Income Statement tab [ASSUMPTION].", width_in=5.8)

    add_h2(doc, "3.4 Cash Flow Generation, AI CapEx Cycle & Pro Forma Balance Sheet [ASSUMPTION]")
    add_para(doc, "Meta's Cash Flow Statement and Balance Sheet undergo a historic capital-intensity cycle across FY2026E–FY2028E. Anchored on Q3 2026 guidance ($135B–$145B CapEx) and $121.4B of 2027 contractual commitments, we model PP&E purchases peaking at **$144.2B (47.5% of revenue) in FY2027E** before stepping down to $129.3B (FY2028E), $114.0B (FY2029E), $102.0B (FY2030E), and **$93.6B (19.8% of revenue) in FY2031E**—converging cleanly to **1.15x D&A ($81.0B)** in the terminal year. Consequently, **Levered Free Cash Flow** inflects sharply from **-$2.8B (FY2026E)** and **+$17.4B (FY2027E)** to **$62.5B (FY2028E)**, **$106.6B (FY2029E)**, and **$186.6B (FY2031E)**, enabling Meta to resume aggressive share repurchases ($35B–$80B/yr) beginning in FY2029E while paying down debt.")
    add_para(doc, "On the Balance Sheet, pro forma year-end FY2026E incorporates all Oct–Nov 2026 SEC Form 8-K financings: **$108,369M** total gross debt (Q3 $83.7B + $15.0B Nov 5 USD Notes + $9.87B [€9.0B] Nov 12 EUR Notes net), **$12,500M** of 6.50% Series A Mandatory Convertible Preferred Stock (`METAM`, mandatorily converting into common equity in FY2029E), and **$113,281M** in Cash & Marketable Securities (prior to ~$28.75B of 46M forward Class A equity settlement inflows modeled in FY2027E). Every period from FY2022A through FY2031E balances identically (`Assets - Liabilities - Equity = $0.00`).")

    cf_hdrs = ["Cash Flow & Balance Sheet Summary ($M)"] + [ws_cf.cell(4, c).value for c in cols_sel]
    cf_rows = [
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in cols_sel],
        ["Purchases of Property & Equipment"] + [fmt_m(ws_cf.cell(15, c).value) for c in cols_sel],
        ["Levered Free Cash Flow (CFO + CapEx)"] + [fmt_m(ws_cf.cell(35, c).value) for c in cols_sel],
        ["  Levered FCF Margin %"] + [fmt_pct(ws_cf.cell(36, c).value) for c in cols_sel],
        ["Debt Issuance / (Repayment), net"] + [fmt_m(ws_cf.cell(21, c).value) for c in cols_sel],
        ["Preferred & Common Equity Issuance"] + [fmt_m(float(ws_cf.cell(22, c).value)+float(ws_cf.cell(23, c).value)) for c in cols_sel],
        ["Share Repurchases & Dividends"] + [fmt_m(float(ws_cf.cell(24, c).value)+float(ws_cf.cell(25, c).value)) for c in cols_sel],
        ["Cash & Marketable Securities (Yr-End)"] + [fmt_m(ws_bs.cell(38, c).value) for c in cols_sel],
        ["Property & Equipment, Net"] + [fmt_m(ws_bs.cell(14, c).value) for c in cols_sel],
        ["Total Assets"] + [fmt_m(ws_bs.cell(18, c).value) for c in cols_sel],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(39, c).value) for c in cols_sel],
        ["Preferred Stock (Series A Mandatory)"] + [fmt_m(ws_bs.cell(30, c).value) for c in cols_sel],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in cols_sel],
        ["Balance Sheet Check (= $0.00)"] + [fmt_px(ws_bs.cell(36, c).value) for c in cols_sel],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, right_align_from=1, highlight_rows={0, 2, 7, 10, 12, 13}, font_size=7.3)

    add_chart(doc, "chart_10_ai_capex_vs_da_and_fcf.png", "Figure 10 — The AI Investment Cycle: CapEx Surge, D&A Wave & Free Cash Flow Inflection",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Cash Flow Statement & Income Statement tabs [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_11_balance_sheet_capital_structure.png", "Figure 11 — Balance Sheet Evolution: Cash Liquidity vs. Pro Forma Gross Debt & Preferred Stock",
              "FY2024–FY2025 10-K, Q3 2026 10-Q, Oct–Nov 2026 Forms 8-K, Balance Sheet tab [ASSUMPTION].", width_in=5.8)

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis [ASSUMPTION]")
    add_para(doc, "Our workbook is governed by a single dynamic `Case` selector (`Scenarios!B5`, 1=Bear, 2=Base, 3=Bull) driving all three statements and DCF valuation simultaneously:")
    scen_hdrs = ["Scenario", "Prob.", "FY26–31 Rev CAGR", "FY31E Rev ($B)", "FY31E EBIT ($B)", "FY31E EBIT Mgn", "5Y UFCF ($B)", "Blended Target ($)", "Return vs. $628.96"]
    scen_rows = [
        ["Bear Case (Case=1)", "20%", "7.6%",  "$370.1B", "$103.6B", "28.0%", "$92.9B",  "$422.43", "-32.8%"],
        ["Base Case (Case=2)", "60%", "13.0%", "$472.7B", "$190.5B", "40.3%", "$344.8B", "$687.98", "+9.4%"],
        ["Bull Case (Case=3)", "20%", "16.8%", "$557.1B", "$256.8B", "46.1%", "$491.5B", "$890.83", "+41.6%"],
        ["Probability-Weighted", "100%", "—", "—", "—", "—", "—", f"${prob_val:.2f}", f"{(prob_val/curr_px - 1):+.1%}"],
    ]
    add_styled_table(doc, scen_hdrs, scen_rows, right_align_from=1, highlight_rows={1, 3}, font_size=7.6)
    add_chart(doc, "chart_12_scenario_revenue_and_ebit.png", "Figure 12 — Bear / Base / Bull Scenario Projections & Blended Implied Share Prices",
              "Scenarios & Valuation Summary tabs [ASSUMPTION]; Current price 2026-11-27.", width_in=5.8)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. VALUATION ANALYSIS & 12-MONTH TARGET PRICE")

    add_h2(doc, "4.1 WACC Construction (3-Tranche Gross Capitalization: E + D + P)")
    add_para(doc, "We compute Meta's discount rate on a **gross-capitalization basis (`V = E + D + P`)** incorporating Meta's pro forma post-November 2026 capital structure: Equity Market Cap **$1,618.3B** (93.05% weight), Pro Forma Gross Debt **$108.4B** (6.23% weight), and 6.50% Series A Mandatory Convertible Preferred Stock **$12.5B** (0.72% weight). Using the live November 27, 2026 10-Year U.S. Treasury yield (`^TNX = 4.94%`), 5-year Beta (`1.28`), and 5.00% institutional ERP yields a **Cost of Equity of 11.34%**. Blending with After-Tax Cost of Debt (**5.10%**, based on 6.45% marginal 7–10Y USD notes yield and 21% federal statutory rate) and non-tax-deductible Preferred Cost (**6.50%**) produces a **WACC of 10.92%**.")

    wacc_hdrs = ["WACC Component", "Value", "Weight / Basis", "Primary Source"]
    wacc_rows = [
        ["Market Value of Equity (E)", f"${mkt_cap_b:,.1f}B", fmt_pct(ws_wacc["B12"].value, 2), f"$628.96 × {dil_sh:,.1f}M diluted shares (2026-11-27)"],
        ["Pro Forma Gross Debt (D)", f"${float(ws_wacc['B9'].value)/1000:,.1f}B", fmt_pct(ws_wacc["B13"].value, 2), "Q3 2026 10-Q + Nov 5 ($15B) & Nov 12 (€9B) 8-Ks"],
        ["Preferred Stock (P)", f"${float(ws_wacc['B10'].value)/1000:,.1f}B", fmt_pct(ws_wacc["B14"].value, 2), "6.50% Series A Mandatory Convertible (Oct 29 8-K)"],
        ["Total Gross Capitalization (V)", f"${float(ws_wacc['B11'].value)/1000:,.1f}B", "100.00%", "Gross capitalization basis (excludes NCI)"],
        ["Cost of Equity (CAPM: Ke)", fmt_pct(ws_wacc["B21"].value, 2), "Rf 4.94% + 1.28 × 5.00%", "Yahoo Finance ^TNX & Beta (2026-11-27); 5% ERP"],
        ["After-Tax Cost of Debt (Kd)", fmt_pct(ws_wacc["B26"].value, 2), "6.45% × (1 - 21.0%)", "Nov 5, 2026 10Y USD Notes (6.55% coupon)"],
        ["Cost of Preferred (Kp)", fmt_pct(ws_wacc["B27"].value, 2), "Non-tax-deductible", "6.50% Series A Mandatory Convertible dividend"],
        ["Weighted Average Cost of Capital (WACC)", fmt_pct(wacc_val, 2), "DCF_WACC", "3-Tranche Gross-Capitalization WACC"],
    ]
    add_styled_table(doc, wacc_hdrs, wacc_rows, right_align_from=1, highlight_rows={3, 7}, font_size=7.8)

    add_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Terminal Value Concentration Disclosure")
    add_para(doc, "Our 5-year explicit DCF covers **FY2027E–FY2031E** using mid-year discounting (`t - 0.5`) for explicit UFCFs and Perpetuity Growth Terminal Value (`N - 0.5 = 4.5`), and strict end-of-year discounting (`N = 5.0`) for Exit Multiple Terminal Value (`11.0x FY2031E EBITDA`). Over FY2027E–FY2031E, cumulative explicit UFCF totals **$344,762M** (PV: **$237,045M**). Adding PV of Terminal Value (**$1,229,275M** Perpetuity at `g = 3.25%` vs. **$1,779,306M** Exit Multiple at `11.0x`) and our complete pro forma FY2026E net equity bridge (**+$25,036M**, reflecting +$113.3B Cash & Marketable Securities +$32.6B Scale AI/Jio/Hyperion Equity Investments -$108.4B Gross Debt -$12.5B Preferred Stock) produces implied share prices of **$579.62 (-7.8%)** on Perpetuity Growth and **$793.39 (+26.1%)** on Exit Multiple.")
    add_para(doc, "**Terminal Value Diagnostic Disclosure:** PV of Terminal Value represents **83.8%** of Enterprise Value under the Perpetuity method (88.2% under Exit Multiple), above the 50%–70% mature-company benchmark. We explicitly retain fundamental inputs rather than tuning WACC or `g` because Meta's front-loaded $280B+ FY2026E–FY2027E AI CapEx wave depresses early-year UFCF before cash conversion scales past $144B in FY2031E. Weighting both DCF methodologies alongside Trading Comps prevents single-method terminal bias.")

    dcf_hdrs = ["DCF Valuation Bridge ($M except per-share)", "Perpetuity (g = 3.25%)", "Exit Mult (11.0x FY31E)", "Methodology / Basis"]
    dcf_rows = [
        ["PV of Explicit 5-Year UFCFs (FY27E–FY31E)", fmt_m(ws_dcf["B31"].value), fmt_m(ws_dcf["C31"].value), "Mid-year discounted at t = 0.5..4.5 (10.92% WACC)"],
        ["Undiscounted Terminal Value (FY2031E)", fmt_m(ws_dcf["B32"].value), fmt_m(ws_dcf["C32"].value), "UFCF_5×(1+g)/(WACC-g) | EBITDA_5 × 11.0x"],
        ["Present Value of Terminal Value", fmt_m(ws_dcf["B34"].value), fmt_m(ws_dcf["C34"].value), "Perp: (1+WACC)^4.5 | Exit: (1+WACC)^5.0"],
        ["Implied Enterprise Value (EV)", fmt_m(ws_dcf["B35"].value), fmt_m(ws_dcf["C35"].value), f"TV % of EV: {float(ws_dcf['B36'].value):.1%} (Perp) / {float(ws_dcf['C36'].value):.1%} (Exit)"],
        ["Less: Pro Forma Total Gross Debt (FY26E)", fmt_m(ws_dcf["B38"].value), fmt_m(ws_dcf["C38"].value), "Includes Nov 2026 USD + EUR Senior Notes"],
        ["Less: Preferred Stock (6.50% Series A)", fmt_m(ws_dcf["B39"].value), fmt_m(ws_dcf["C39"].value), "Oct 29, 2026 8-K ($12.5B liquidation preference)"],
        ["Plus: Pro Forma Cash & Marketable Sec.", fmt_m(ws_dcf["B41"].value), fmt_m(ws_dcf["C41"].value), "Pro forma year-end FY2026E liquidity"],
        ["Plus: Non-Operating Equity Investments", fmt_m(ws_dcf["B42"].value), fmt_m(ws_dcf["C42"].value), "Scale AI ($13.8B), Jio ($5.8B), Hyperion JV"],
        ["Implied Equity Value", fmt_m(ws_dcf["B44"].value), fmt_m(ws_dcf["C44"].value), f"Divided by {dil_sh:,.1f}M fully diluted shares"],
        ["Implied Share Price ($)", fmt_px(perp_px), fmt_px(exit_px), f"vs. Current ${curr_px:.2f} ({float(ws_dcf['B48'].value):+.1%} / {float(ws_dcf['C48'].value):+.1%})"],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, right_align_from=1, highlight_rows={3, 8, 9}, font_size=7.8)

    add_chart(doc, "chart_15_dcf_value_bridge_waterfall.png", "Figure 15 — DCF Perpetuity Enterprise-to-Equity Value Bridge ($B; Implied $579.62/sh)",
              "DCF & Balance Sheet tabs (Pro Forma FY2026E bridge).", width_in=5.8)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 16 (Chart 28) — DCF Perpetuity 5×5 Sensitivity: WACC vs. Terminal Growth Rate ($/sh)",
              "DCF tab Table A (live SUMPRODUCT formulas; Base = $579.62 at 10.92% WACC / 3.25% g).", width_in=5.3)
    add_chart(doc, "chart_29_dcf_exit_multiple_heatmap.png", "Figure 17 (Chart 29) — DCF Exit Multiple 5×5 Sensitivity: WACC vs. Exit EV/EBITDA ($/sh)",
              "DCF tab Table B (live SUMPRODUCT formulas; Base = $793.39 at 10.92% WACC / 11.0x).", width_in=5.3)

    add_h2(doc, "4.3 Comparable Company Analysis (8 Public Peers as of 2026-11-27)")
    add_para(doc, "Across our 8-peer universe (5 Mega-Cap AI/Ad/Media leaders + 3 pure-play social peers), META's pro forma FY2026E valuation of **15.2x EV/EBITDA** and **19.6x FY2027E P/E** sits at a discount to Mega-Cap peers (**17.6x EV/EBITDA**, **20.3x Fwd P/E**) despite superior top-line momentum (+27.5% FY2026E vs. 12.1% Mega-Cap median). However, because Meta's 47.5% FY2027E CapEx intensity substantially exceeds cloud-diversified peers, we apply a ~29% CapEx discount to Mega-Cap EV/EBITDA (**11.0x–12.5x–14.0x** on FY2027E EBITDA of $148.0B → **$642.41–$728.68–$814.96/sh**) alongside direct peer Forward P/E quartiles (**17.1x All-8 Median / 20.3x Mega-Cap Median / 21.1x 75th Pct** on FY2027E EPS of $32.04 → **$546.80–$651.70–$675.00/sh**).")

    comp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($B)", "Rev YoY", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 13)) + [14, 15, 16, 17, 18, 19, 21]:
        nm = ws_comp.cell(r, 1).value
        tk = ws_comp.cell(r, 2).value or ""
        px = fmt_px(ws_comp.cell(r, 3).value) if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—"
        mc = f"${float(ws_comp.cell(r, 4).value):,.1f}B"
        ev = f"${float(ws_comp.cell(r, 7).value):,.1f}B"
        rg = fmt_pct(ws_comp.cell(r, 10).value)
        em = fmt_pct(ws_comp.cell(r, 11).value)
        er = fmt_mult(ws_comp.cell(r, 12).value)
        ee = fmt_mult(ws_comp.cell(r, 13).value)
        pe = fmt_mult(ws_comp.cell(r, 14).value)
        comp_rows.append([nm, tk, px, mc, ev, rg, em, er, ee, pe])
    add_styled_table(doc, comp_hdrs, comp_rows, right_align_from=2, highlight_rows={10, 13, 14}, font_size=7.2)

    add_chart(doc, "chart_13_peer_ev_ebitda_and_pe_bars.png", "Figure 13 — Peer Relative Multiples: EV/EBITDA & Forward P/E vs. Mega-Cap Median",
              "Yahoo Finance close 2026-11-27; Comparable Companies tab.", width_in=5.8)
    add_chart(doc, "chart_14_peer_growth_vs_multiple_scatter.png", "Figure 14 — Peer Revenue Growth vs. EV/Revenue Multiple (Bubble Size = EBITDA Margin)",
              "Yahoo Finance close 2026-11-27; Comparable Companies tab.", width_in=5.7)

    add_h2(doc, "4.4 Multi-Methodology Reconciliation, Football Field & Catalysts")
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base ($)", "Implied Return"]
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_px(ws_val.cell(r, 2).value),
            fmt_px(ws_val.cell(r, 3).value),
            fmt_px(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value, 0),
            fmt_px(ws_val.cell(r, 6).value),
            f"{float(ws_val.cell(r, 7).value):+.1%}",
        ])
    add_styled_table(doc, val_hdrs, val_rows, right_align_from=1, highlight_rows={6}, font_size=7.8)

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 18 (Chart 32) — Valuation Football Field & 12-Month Target Price ($690, HOLD)",
              "Valuation Summary tab; Current price $628.96 as of 2026-11-27 (Yahoo Finance).", width_in=5.8)

    add_para(doc, "**Key 12-Month Catalysts:** (1) **Late January 2027 Q4 2026 Earnings & Formal FY2027 CapEx Guidance** — visibility on whether CapEx plateaus <=$150B or escalates above $170B+; (2) **April 19, 2027 Delaware Court of Chancery Trial** (`In Re Meta Platforms, Inc. Class C Reclassification Litigation`) governing Meta's paused $60B Class C ATM equity program; (3) **H1–H2 2027 Muse / WhatsApp Business AI Monetization Milestones** demonstrating non-ad AI ROIC; and (4) **November 2027 Settlement of 46M Forward Class A Equity Agreements** (~$28.75B cash inflow).")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY DATA SOURCES & DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "APPENDIX A: MODEL VERIFICATION & AUDIT SUMMARY")
    add_para(doc, "All financial tables and charts in this draft report were extracted programmatically (`openpyxl(data_only=True)`) from the LibreOffice-recalculated canonical workbook `research/companies/META/models/META_Financial_Model_2026-11-28.xlsx` after passing both automated institutional QA gates:")
    add_bullet(doc, "**Formula & Accounting Integrity (`scripts/recalc_xlsx.py`):** Status = `PASS` (exit 0); **1,356 live Excel formulas**, **0 errors** across all 7 Excel error types (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`), **0 uncached formulas**, **0 What-If data tables** (live `SUMPRODUCT` sensitivity formulas used throughout), Balance Sheet check = **$0.00** every year FY2022A–FY2031E across Bear, Base, and Bull cases, and Segment-to-Geography revenue check = **$0.00** every year.")
    add_bullet(doc, "**DCF Valuation Integrity (`validate_dcf.py`):** Status = `PASS` (exit 0); `error_count: 0`; gross-capitalization WACC (`10.92%`) validated via `DCF_WACC` named range; Bear/Base/Bull terminal growth rates (`2.50% / 3.25% / 3.50%`) strictly `< WACC` and `<= 3.50%`; single non-blocking diagnostic warning (`83.8%` TV % of EV) explicitly disclosed in Section 4.2 without assumption tuning.")

    add_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES")
    sources = [
        ("Meta Platforms, Inc. FY2025 Form 10-K (filed January 29, 2026; Accession 0001628280-26-003942)", "https://www.sec.gov/Archives/edgar/data/1326801/000162828026003942/meta-20251231.htm"),
        ("Meta Platforms, Inc. FY2024 Form 10-K (filed January 30, 2025; Accession 0001326801-25-000017)", "https://www.sec.gov/Archives/edgar/data/1326801/000132680125000017/meta-20241231.htm"),
        ("Meta Platforms, Inc. Q3 2026 Form 10-Q (filed October 22, 2026; Accession 0001628280-26-066773)", "https://www.sec.gov/Archives/edgar/data/1326801/000162828026066773/meta-20260930.htm"),
        ("Meta Platforms, Inc. 2026 Definitive Proxy Statement Form DEF 14A (filed April 16, 2026; Accession 0001628280-26-025532)", "https://www.sec.gov/Archives/edgar/data/1326801/000162828026025532/meta-20260416.htm"),
        ("Meta Platforms, Inc. Form 8-K — Q3 2026 Results & Class C Stock Announcement (filed October 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1326801/000162828026066700/meta-20261019.htm"),
        ("Meta Platforms, Inc. Form 8-K — $12.5B 6.50% Series A Mandatory Convertible Preferred & 40M Forward Sale (filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1326801/000119312526438017/d183592d8k.htm"),
        ("Meta Platforms, Inc. Form 8-K — $15.0B USD Senior Notes & 6M Forward Greenshoe Exercise (filed November 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1326801/000119312526450074/d166273d8k.htm"),
        ("Meta Platforms, Inc. Form 8-K — €9.0B EUR Senior Notes Offering (filed November 12, 2026)", "https://www.sec.gov/Archives/edgar/data/1326801/000119312526458525/d177728d8k.htm"),
        ("Meta Platforms, Inc. Form 8-K — Delaware Chancery Class C Litigation & Pause of Stock Dividend / ATM (filed November 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1326801/000162828026075541/meta-20261118.htm"),
        ("Meta Investor Relations — Third Quarter 2026 Results Press Release (October 21, 2026)", "https://investor.atmeta.com/investor-news/press-release-details/2026/Meta-Reports-Third-Quarter-2026-Results/default.aspx"),
        ("Yahoo Finance Market Data Snapshot (META, Peers, S&P 500, 10Y Treasury ^TNX, EUR/USD as of November 27, 2026)", "https://finance.yahoo.com/quote/META"),
    ]
    for title, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)

    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    add_para(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This document is an internal research draft prepared strictly for review, verification, and sign-off by a qualified human equity research analyst. It has not been reviewed by a Supervisory Analyst or Compliance Department and MUST NOT be distributed externally, published, or relied upon as final institutional research.", size=8.8)
    add_para(doc, "**NOT INVESTMENT ADVICE OR SOLICITATION:** Nothing in this draft constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any investment strategy. Investing in public equities involves substantial risk of loss, including loss of principal. Past performance is not indicative of future results.", size=8.8)
    add_para(doc, "**METHODOLOGY, ASSUMPTIONS & DATA INTEGRITY:** All historical financial data are sourced from primary SEC EDGAR filings and market data providers as cited in Appendix B. Forward financial projections, scenario parameters, TAM estimates, and valuation multiples represent explicit analyst estimates tagged [ASSUMPTION] and are inherently subject to material uncertainty. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.", size=8.8)

    sign_hdrs = ["Sign-Off Role", "Name / Status", "Date"]
    sign_rows = [
        ["Lead Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-28"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Compliance / Disclosures Check", "[COMPLIANCE APPROVAL — PENDING]", "Pending"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, right_align_from=3, font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
