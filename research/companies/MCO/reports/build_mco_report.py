#!/usr/bin/env python3
"""
Task 5: Programmatically assemble Moody's Corporation (NYSE: MCO) Institutional Initiating Coverage Draft (.docx)
Reads live cached values from recalculated MCO_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim into native Word styles, embeds all 16 Task 4 300 DPI PNG charts
at <= 6.0" width, builds clickable Data Sources hyperlinks, and appends Mandatory Disclosures.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = Path("research/companies/MCO")
MODEL_PATH = BASE_DIR / "models/MCO_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE_DIR / "reports/MCO_Research_Document_2026-11-28.md"
TASK3_PATH = BASE_DIR / "reports/MCO_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/MCO_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
WHITE_HEX = "FFFFFF"
DARK_GREY = RGBColor(0x59, 0x59, 0x59)
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
BLACK_RGB = RGBColor(0x00, 0x00, 0x00)
FONT_NAME = "Carlito"  # Metric-compatible with Calibri & pre-installed in Linux/LibreOffice


def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([rFonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text, base_size=9.5, base_color=BLACK_RGB, force_bold=False):
    """Parse markdown **bold**, *italic*, and `code` cleanly into native Word runs (zero raw syntax!)."""
    text = text.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = FONT_NAME
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.bold = force_bold
                    r.font.name = FONT_NAME
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp)
                    r.bold = force_bold
                    r.font.name = FONT_NAME
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_sec_banner(doc, title, level=1):
    if level == 1:
        p = doc.add_heading(title, level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        for r in p.runs:
            r.font.name = FONT_NAME
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
        # Add subtle bottom border to H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    else:
        p = doc.add_heading(title, level=2)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        for r in p.runs:
            r.font.name = FONT_NAME
            r.font.size = Pt(11.5)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
    return p


def add_body_p(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text, marker="• ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.2)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.bold = True
    mr.font.name = FONT_NAME
    mr.font.size = Pt(size)
    mr.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename, caption, source, width_inches=5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True
    cr.font.name = FONT_NAME
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = FONT_NAME
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = DARK_GREY


def add_styled_table(doc, headers, rows, caption=None, source=None, col_widths=None,
                     highlight_rows=None, right_align_from=1, font_size=8.2):
    highlight_rows = highlight_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = FONT_NAME
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, 55, 55, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = MBLUE_HEX if is_hl else (LGREY_HEX if i % 2 == 1 else WHITE_HEX)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 40, 40, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val)
            r = p.add_run(txt)
            r.bold = is_hl or (j == 0 and txt.startswith("Total"))
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.font.color.rgb = BLACK_RGB
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = FONT_NAME
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = DARK_GREY
    return tbl


def fmt_num(v, kind="int"):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "N/A"
    if kind == "int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "usd":
        return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"
    if kind == "dec":
        return f"${v:,.2f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "sh":
        return f"{v:,.1f}"
    return str(v)


def render_task1_sections(doc, md_text, chart_hooks):
    """Parse Task 1 markdown sections 1..9 cleanly into native Word paragraphs, subheadings, tables & inline charts."""
    # Extract between "## 1. COMPANY OVERVIEW" and "## 10. DATA SOURCES"
    m = re.search(r"(## 1\. COMPANY OVERVIEW.*?)## 10\. DATA SOURCES", md_text, re.S)
    body = m.group(1).strip() if m else md_text

    lines = body.splitlines()
    i = 0
    current_sec_num = None
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("## "):
            # Before starting next major section, fire any end-of-section chart hooks
            if current_sec_num and current_sec_num in chart_hooks:
                for fn, cap, src in chart_hooks[current_sec_num]:
                    add_chart(doc, fn, cap, src)
            title = ln[3:].strip()
            sec_m = re.match(r"(\d+)\.", title)
            current_sec_num = int(sec_m.group(1)) if sec_m else None
            add_sec_banner(doc, f"Company 101 — {title}" if current_sec_num and current_sec_num <= 8 else title, level=1)
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_banner(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            # Markdown table
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_c = [c.strip().replace("**", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                t_rows.append(row_c)
                i += 1
            add_styled_table(doc, hdrs, t_rows, right_align_from=99, font_size=8.3)
            continue
        if re.match(r"^(\d+\.\s+|\-\s+)", ln):
            cleaned = re.sub(r"^(\d+\.\s+|\-\s+)", "", ln)
            add_bullet_p(doc, cleaned, marker="■ " if ln[0].isdigit() else "• ")
            i += 1
            continue
        add_body_p(doc, ln)
        i += 1
    if current_sec_num and current_sec_num in chart_hooks:
        for fn, cap, src in chart_hooks[current_sec_num]:
            add_chart(doc, fn, cap, src)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cm = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Live Headline Metrics from Excel
    cur_px = float(ws_dcf["C8"].value)          # 487.94
    tgt_px = float(ws_val["C16"].value)         # 480.00
    px_ret = float(ws_val["C17"].value)         # -1.6%
    tot_ret = float(ws_val["C19"].value)        # -0.8%
    rating = str(ws_val["C20"].value)           # Hold
    mcap_b = float(ws_dcf["C12"].value) / 1000  # 84.9B
    ev_b = float(ws_dcf["C18"].value) / 1000    # 89.9B
    wacc_v = float(ws_wacc["C30"].value)        # 9.69%
    tg_v = float(ws_dcf["C20"].value)           # 3.25%
    exit_m = float(ws_dcf["C21"].value)         # 20.5x
    perp_px = float(ws_dcf["C50"].value)        # 335.67
    exit_px = float(ws_dcf["D50"].value)        # 534.83
    bear_px = float(ws_val["F24"].value)        # 362.00
    bull_px = float(ws_val["F26"].value)        # 582.00
    pw_ev = float(ws_val["F27"].value)          # 476.80

    doc = Document()

    # Page margins: 0.70" top/bottom, 0.75" left/right -> 7.0" usable width (charts capped <= 6.0" per spec)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Moody's Corporation (NYSE: MCO) — Initiating Coverage")
        hr.font.name = FONT_NAME
        hr.font.size = Pt(7.8)
        hr.font.italic = True
        hr.font.color.rgb = DARK_GREY

        # Footer with Draft Notice + PAGE of NUMPAGES
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = FONT_NAME
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = DARK_GREY
        r_pg = fp.add_run()
        r_pg.font.name = FONT_NAME
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = DARK_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = FONT_NAME
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = DARK_GREY
        r_num = fp.add_run()
        r_num.font.name = FONT_NAME
        r_num.font.size = Pt(7.8)
        r_num.font.color.rgb = DARK_GREY
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = banner_tbl.rows[0].cells[0]
    set_cell_bg(c0, "991B1B")
    set_cell_margins(c0, 35, 35, 80, 80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True
    r0.font.name = FONT_NAME
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c1 = banner_tbl.rows[1].cells[0]
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c1, 70, 70, 90, 90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE   |   MOODY'S CORPORATION (NYSE: MCO)   |   November 28, 2026")
    r1.bold = True
    r1.font.name = FONT_NAME
    r1.font.size = Pt(12.5)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in banner_tbl.rows:
        row.cells[0].width = Inches(7.0)

    # Spacer
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(3)
    sp0.paragraph_format.space_after = Pt(3)

    # Top 2-Column Tearsheet Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.90)
    right_c.width = Inches(4.10)
    set_cell_bg(left_c, LGREY_HEX)
    set_cell_margins(left_c, 45, 45, 70, 70)
    set_cell_margins(right_c, 25, 25, 45, 15)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(1.5)
    lr_hdr = lp.add_run(f"RATING: {rating.upper()}")
    lr_hdr.bold = True
    lr_hdr.font.name = FONT_NAME
    lr_hdr.font.size = Pt(12)
    lr_hdr.font.color.rgb = NAVY_RGB

    kv_lines = [
        ("Current Price (Nov 27, 2026):", f"${cur_px:.2f}"),
        ("12-Month Target Price:", f"${tgt_px:.2f} ({px_ret*100:+.1f}%)"),
        ("Dividend Yield / Total Return:", f"0.84% / {tot_ret*100:+.1f}%"),
        ("Bear / Bull Scenario Range:", f"${bear_px:.0f} / ${bull_px:.0f}"),
        ("52-Week Trading Range:", "$402.30 – $546.90"),
        ("Market Cap (TSM Diluted):", f"${mcap_b:.1f}B"),
        ("Enterprise Value (Full Bridge):", f"${ev_b:.1f}B"),
        ("FY2026E / FY2027E Adj. EPS:", f"${ws_is['H34'].value:.2f} / ${ws_is['I34'].value:.2f}"),
        ("EV / LTM GAAP EBITDA:", f"{ws_cm['M20'].value:.1f}x"),
        ("WACC / Terminal g / Exit:", f"{wacc_v*100:.2f}% / {tg_v*100:.2f}% / {exit_m:.1f}x"),
    ]
    for k, v in kv_lines:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0.8)
        rk = p.add_run(k + " ")
        rk.font.name = FONT_NAME
        rk.font.size = Pt(7.8)
        rk.font.color.rgb = DARK_GREY
        rv = p.add_run(v)
        rv.bold = True
        rv.font.name = FONT_NAME
        rv.font.size = Pt(7.9)
        rv.font.color.rgb = BLACK_RGB

    p_an = left_c.add_paragraph()
    p_an.paragraph_format.space_before = Pt(3)
    p_an.paragraph_format.space_after = Pt(0)
    ra = p_an.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = FONT_NAME
    ra.font.size = Pt(7.2)
    ra.font.italic = True
    ra.font.color.rgb = RED_RGB

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_after = Pt(1.5)
    rcap = rp.add_run("Figure 1 — MCO 2-Year Price vs. S&P 500 & SPGI")
    rcap.bold = True
    rcap.font.name = FONT_NAME
    rcap.font.size = Pt(8.3)
    rcap.font.color.rgb = NAVY_RGB
    rimg_p = right_c.add_paragraph()
    rimg_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rimg_p.paragraph_format.space_after = Pt(1)
    rimg_p.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.42))
    rsrc = right_c.add_paragraph()
    rsrc.paragraph_format.space_after = Pt(0)
    rsr = rsrc.add_run("Source: Yahoo Finance (Nov 27, 2026); internal draft target ($480.00).")
    rsr.italic = True
    rsr.font.name = FONT_NAME
    rsr.font.size = Pt(7.0)
    rsr.font.color.rgb = DARK_GREY

    # Section bar on Page 1
    bar_p = doc.add_paragraph()
    bar_p.paragraph_format.space_before = Pt(3)
    bar_p.paragraph_format.space_after = Pt(2.5)
    pPr = bar_p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LBLUE_HEX}"/>'))
    br = bar_p.add_run("  INITIATING COVERAGE — HOLD | ELITE RATINGS & RISK SAAS COMPOUNDER FULLY PRICED AT 4.94% 10Y YIELDS")
    br.bold = True
    br.font.name = FONT_NAME
    br.font.size = Pt(9.0)
    br.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at HOLD with a $480.00 12-Month Target Price (-1.6% price / -0.8% total return).** Moody's combines a regulated credit-ratings duopoly (MIS; $4,446M LTM revenue, 66.6% 9M 2026 Adj. Operating Margin) with a 99%-recurring risk software & data franchise (MA; $3,730M LTM revenue, $3,688M ARR +8% YoY). While our Base Case models an 8.7% FY25–FY30E revenue CAGR ($7,718M to $11,735M) and 14.8% GAAP Diluted EPS CAGR ($13.67 to $27.20) [ASSUMPTION], shares at $487.94 (21.7x LTM EV/EBITDA; 25.4x FY27E Adj. EPS) already price in substantial compounding amid a 4.94% U.S. 10-year Treasury yield.",
        "**2027–2029 Refinancing Wall, AI Infrastructure & Private Credit Anchor MIS Growth.** Despite Q3 2026 leveraged-finance softness (HY revenue -40% YoY, bank loans -27% YoY), MIS Investment Grade surged +18% YoY on hyperscaler AI financing ($800B–$1T projected annual capex) and PPIF grew +11% YoY. Global rated corporate maturities peaking near $2.95T in 2028 (~$1.2T U.S. leveraged 2027–2029) and Moody's 60% FY25 private-credit ratings expansion support a 9.1% FY25–FY30E MIS revenue CAGR [ASSUMPTION].",
        "**Moody's Analytics Scaling to 99% Recurring Revenue & 35%+ Margins Under New SaaS Leadership.** Divesting Learning Solutions (4Q25) and Regulatory Solutions (2Q26; $294M cumulative gain) sharpened MA's software purity ($4.4B RPO, 35.3% 3Q26 Adj. Operating Margin +100 bps YoY). Newly appointed MA CEO Christina Kosmowski (ex-LogicMonitor/Slack/Salesforce) is positioned to expand Decision Solutions (+10% ARR) and GenAI connected intelligence while lifting consolidated GAAP EBITDA margins from 50.6% LTM to 54.9% by FY30E [ASSUMPTION].",
        "**Balanced Risk/Reward; Await Entry Below $430 or Lower Discount Rates.** Our $480.00 target blends Perpetuity DCF ($335.67, 25% wt; WACC 9.69%, g 3.25%), Exit Multiple DCF ($534.83, 35% wt; 20.5x FY30E EBITDA), EV/FY27E EBITDA Comps ($531.11, 25% wt; 20.5x), and Forward P/E ($509.22, 15% wt; 26.5x), reconciling tightly with our $476.80 probability-weighted scenario EV (Bear $362 / Base $480 / Bull $582). Key risks include HY credit-spread widening, private-credit disintermediation by KBRA/DBRS, and AI seat compression in MA.",
    ]
    for b in p1_bullets:
        bp = add_bullet_p(doc, b, marker="■ ", size=7.6)
        bp.paragraph_format.space_after = Pt(1.4)
        bp.paragraph_format.line_spacing = 1.03

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A..FY27E — single-line labels for compact fit)
    p1_cols = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Summary Metrics ($M, except per share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_num(ws_is.cell(5, c).value, "usd") for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_num(ws_is.cell(6, c).value, "pct") for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_num(ws_is.cell(12, c).value, "usd") for c in p1_cols],
        ["GAAP EBITDA ($M; Retains SBC)"] + [fmt_num(ws_is.cell(29, c).value, "usd") for c in p1_cols],
        ["GAAP EBITDA Margin (%)"] + [fmt_num(ws_is.cell(30, c).value, "pct") for c in p1_cols],
        ["Non-GAAP Adj. Operating Margin (%)"] + [fmt_num(ws_is.cell(32, c).value, "pct") for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_num(ws_is.cell(26, c).value, "dec") for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_num(ws_is.cell(34, c).value, "dec") for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_num(ws_cf.cell(34, c).value, "usd") for c in p1_cols],
        ["P / E (Non-GAAP Adj. EPS)"] + [fmt_num(cur_px / ws_is.cell(34, c).value, "mult") for c in p1_cols],
        ["EV / GAAP EBITDA (Full Bridge EV)"] + [fmt_num(float(ws_dcf["C18"].value) / ws_is.cell(29, c).value, "mult") for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        source="MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY27E draft model [ASSUMPTION]. 'A' = actual; 'E' = estimate. Multiples at $487.94 (Nov 27, 2026).",
        col_widths=[2.75, 0.85, 0.85, 0.85, 0.85, 0.85],
        highlight_rows={0, 3, 7}, font_size=7.4
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, 22, 22, 45, 45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_sec_banner(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (or review LibreOffice PDF export) to refresh dynamic page numbers.", size=8.3)

    toc_guide = [
        ["Section", "Coverage Scope & Primary Deliverables"],
        ["Page 1: Initiating Coverage", "Rating box (HOLD, $480 Target), Figure 1 stock chart, 4 thesis bullets, FY23A–FY27E financial summary"],
        ["1. Investment Thesis & Risk Matrix", "4 core investment pillars, disconfirming evidence, 12 categorized risks across 4 categories"],
        ["2. Company 101 (Sections 1–9)", "Verbatim institutional deep-dive: Overview, History, Management/Governance, Products, GTM, Industry, Comps, TAM, Risks"],
        ["3. Financial Analysis & Scenarios", "FY22A–LTM 3Q26A performance, FY26E–FY30E Base assumptions [ASSUMPTION], Bear/Base/Bull scenarios, full 3-statement extracts"],
        ["4. Valuation Analysis", "Gross-debt WACC (9.69%), 5Y Mid-Year DCF (Perp & Exit), 5x5 Sensitivity Heatmap, 7-Peer Comps, Football Field & Catalysts"],
        ["Appendices A, B & C", "Extended Balance Sheet & Debt Wall, Data Sources (clickable URLs), Mandatory Disclosures & Analyst Review Sign-Off"],
    ]
    add_styled_table(doc, toc_guide[0], toc_guide[1:], col_widths=[2.1, 4.9], right_align_from=99, font_size=8.6)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_sec_banner(doc, "1. Investment Thesis & Key Risks", level=1)

    add_sec_banner(doc, "1.1 Investment Thesis — Four Structural Pillars", level=2)
    add_body_p(doc, "Moody's Corporation (NYSE: MCO) represents a rare dual-engine financial compounder that pairs one of the world's highest-margin regulated oligopolies (Moody's Investors Service, ~64%–67% Adjusted Operating Margin) with a fast-scaling, 99%-recurring vertical risk intelligence SaaS franchise (Moody's Analytics, $3,688M ARR as of September 30, 2026). Our **HOLD** rating ($480.00 target price vs. $487.94 current price) reflects **valuation discipline rather than fundamental skepticism**: we hold deep conviction in Moody's 5-year earnings compounding trajectory, but recognize that 4.94% 10-year Treasury yields and a 21.7x LTM EV/EBITDA multiple limit near-term re-rating upside.")

    pillars = [
        "**Pillar 1 — Regulated Duopoly Pricing Power & 2027–2029 Refinancing Wall:** Alongside S&P Global Ratings, MIS forms an entrenched ~80%–85% global credit-ratings duopoly [ASSUMPTION] backed by SEC NRSRO status, institutional bond-index mandates, and a 115-year default-history moat. Because a Moody's rating compresses an issuer's borrowing spread by 20–50+ bps against a ~5–9 bps upfront fee, MIS commands durable 3%–4% annual pricing power. Looking ahead, global corporate debt maturities peak near $2.95T in 2028 (S&P Global Ratings, April 2026), including ~$1.2T in U.S. leveraged loans and high-yield bonds maturing in 2027–2029 (PitchBook LCD). Combined with $800B–$1.0T in annual hyperscaler AI infrastructure capex (driving +18% YoY MIS Investment Grade revenue in Q3 2026), MIS is poised to compound revenue at a 9.1% Base Case CAGR through FY2030E ($4,119M to $6,378M) [ASSUMPTION].",
        "**Pillar 2 — Moody's Analytics Pure-Play SaaS Transformation & Margin Runway:** Management's divestitures of MA Learning Solutions (Q4 2025) and MA Regulatory Solutions (Q2 2026; $294M cumulative pre-tax gain) eliminated lower-margin transactional drag, lifting MA recurring revenue to 99% of segment revenue in 9M 2026 (Q3 2026 Earnings Release). MA ARR reached $3,688M (+8% YoY) led by Decision Solutions (+10% YoY: KYC +12%, Insurance/RMS +10%, Banking +8%), supported by $4.4B in RPO and 93%–94% retention. With newly appointed MA CEO Christina Kosmowski (ex-LogicMonitor, Slack, Salesforce) scaling GenAI Research Assistant, Orbis/CAPE Analytics geospatial risk, and CreditLens/Numerated commercial lending, MA Adjusted Operating Margins (35.3% in Q3 2026, +100 bps YoY) have clear line of sight toward 38%–40%+ over the medium term [ASSUMPTION].",
        "**Pillar 3 — Private Credit Evolution from Disintermediation Threat to Secular Growth Engine:** Moody's Ratings projects private credit AUM to double from >$2T in 2026 toward $4T by 2030 (Moody's Insights, April 2026). Rather than bypassing ratings, institutional insurance capital requirements (NAIC RBC), BDCs, fund finance, and asset-backed finance ('ABF') increasingly mandate independent credit assessments — fueling 60% private-credit revenue growth at Moody's in FY2025. Strategic alliances with MSCI (April 2025) and Allvue (October 2026) further cement MA as the risk-grading standard for private credit portfolios.",
        "**Pillar 4 — Asset-Light Cash Conversion, Aggressive Buybacks & Valuation Discipline:** Capital intensity remains minimal (4.2%–4.3% normalized CapEx/revenue, temporarily elevated to ~5.4% / $449M in FY2026E for the 200 Liberty Street HQ build-out), enabling $2,977M in LTM FCF (36.4% FCF margin) and $3.1B returned to shareholders in 9M 2026 ($2.6B buybacks). Berkshire Hathaway's 26-year, 13.9%–14.3% anchor ownership validates long-term compounding durability. However, with 10Y Treasury yields at 4.94% pushing WACC to 9.69%, Perpetuity DCF implies $335.67 vs. Exit Multiple DCF ($534.83) and Comps ($509–$531), anchoring our balanced $480.00 target.",
    ]
    for p_txt in pillars:
        add_bullet_p(doc, p_txt, marker="■ ")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Moody's Consolidated Revenue ($M) & YoY Growth (FY2022A–FY2030E)",
              "MCO FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_07_recurring_vs_transactional_mix.png",
              "Figure 7 — Consolidated Recurring vs. Transactional Revenue Mix (FY2022A–FY2030E)",
              "MCO FY2024/FY2025 10-K, Q3 2026 8-K; FY26E–FY30E Base Case [ASSUMPTION].")

    add_sec_banner(doc, "1.2 Summary Risk Assessment Matrix (12 Risks Across 4 Categories)", level=2)
    risk_rows = [
        ["Company", "MIS Issuance Volatility", "High / High", "67%–68% transactional MIS mix; 3Q26 HY -40%, loans -27%; mitigated by 46% MA recurring base"],
        ["Company", "MA Leadership Handover", "Mod. / Mod.", "Former MA head Stephen Tulenko exited Sep 2025; Christina Kosmowski appointed 2026"],
        ["Company", "MA Goodwill Concentration", "Mod. / Low-Mod", "$7,998M goodwill + intangibles (53.9% of assets; 94% in MA); protected by +18% FY25 MA OI"],
        ["Company", "Cyber & Model Failure", "High / Low", "Sensitive issuer data & RMS cat models; mitigated by ISO 27001 & cyber governance"],
        ["Industry", "Private Credit & KBRA/DBRS", "Mod-High / Mod.", "Direct lending disintermediation & niche CRA share gains; offset by 60% FY25 PC growth"],
        ["Industry", "GenAI Seat Compression", "Mod-High / Mod.", "LLMs pressuring R&I (+3% 3Q26 OCC) & D&I seats; countered via API/MCP & proprietary Orbis"],
        ["Industry", "NRSRO Regulatory Scrutiny", "High / Mod.", "SEC/ESMA/FCA oversight & sovereign downgrade politics; high compliance raises entry barriers"],
        ["Financial", "Refinancing & Buyback Cash", "Mod. / Low-Mod", "Legacy 0.95%–1.75% Euro notes rolling to ~4.1%+; S&P A- / Fitch BBB+ & $2.98B LTM FCF"],
        ["Financial", "Multiple Compression", "Mod-High / Mod.", "21.7x LTM EBITDA / 25.4x Fwd P/E vulnerable if MA ARR slows <7% or MIS pauses"],
        ["Macro", "4.94% UST & Spread Widening", "High / Mod-High", "MCO guides Fed/ECB hike, HY spreads ~300 bps & 3.8% defaults; mandatory 2028 wall floor"],
        ["Macro", "Geopolitics & Energy Shock", "Mod. / Mod.", "Middle East conflict & Euro GDP (0.5%–1.5%) risk; boosts MA KYC/sanctions demand"],
        ["Macro", "Foreign Exchange (45% Intl)", "Mod. / Mod.", "30.1% EMEA & 8.9% APAC exposure; naturally hedged via Euro senior notes & $3.9B swaps"],
    ]
    add_styled_table(
        doc, ["Category", "Risk Factor", "Sev. / Lik.", "Quantified Exposure & Mitigating Factors"],
        risk_rows, caption="Table 1 — Summary of Key Investment Risks (Detailed Analysis in Company 101 Section 9)",
        source="MCO FY2025 10-K Item 1A, Q3 2026 10-Q & 8-K, internal analyst risk assessment.",
        col_widths=[0.85, 1.55, 0.95, 3.65], right_align_from=99, font_size=8.0
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE WITH INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    task1_text = TASK1_PATH.read_text(encoding="utf-8")
    task1_chart_hooks = {
        1: [
            ("chart_03_revenue_by_product_stacked_area.png",
             "Figure 3 — Revenue by Segment: MIS vs. Moody's Analytics (FY2022A–FY2030E)",
             "MCO FY2024/FY2025 Form 10-K Note 21; FY26E–FY30E Base Case [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Figure 4 — Consolidated Revenue by Geography (FY2022A–FY2030E)",
             "MCO FY2024/FY2025 10-K Note 21, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION]."),
        ],
        3: [
            ("chart_27_ownership_structure.png",
             "Figure 27 — Beneficial Ownership Structure: Berkshire Hathaway 13.90% Anchor Stake",
             "MCO 2026 Definitive Proxy Statement DEF 14A (Table 72, filed March 4, 2026)."),
        ],
        4: [
            ("chart_05_mis_subsegment_mix.png",
             "Figure 5 — Moody's Investors Service (MIS) Revenue by Line of Business (FY2022A–FY2030E)",
             "MCO FY2024/FY2025 10-K, Q3 2026 8-K; FY26E–FY30E Base Case [ASSUMPTION]."),
            ("chart_06_ma_arr_by_lob.png",
             "Figure 6 — Moody's Analytics ARR Expansion by Line of Business (FY2024–3Q 2026)",
             "MCO Q4 2025 Earnings Release (Table 43) & Q3 2026 Earnings Release (Table 37)."),
        ],
        7: [
            ("chart_16_competitive_positioning.png",
             "Figure 16 — Peer Valuation Regression: LTM EBITDA Margin vs. EV/EBITDA Multiple",
             "Yahoo Finance (Nov 27, 2026) & MCO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab)."),
        ],
    }
    render_task1_sections(doc, task1_text, task1_chart_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_sec_banner(doc, "3. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)

    add_sec_banner(doc, "3.1 Historical Financial Performance (FY2022A–LTM 3Q26A)", level=2)
    add_body_p(doc, "Moody's historical trajectory across FY2022A–LTM 3Q26A demonstrates both the cyclical operating leverage of MIS and the compounding resilience of MA. Following the 2022 global rate-hike issuance freeze (consolidated revenue $5,468M, GAAP EBIT margin 34.4%, FCF $1,191M), Moody's delivered three consecutive years of powerful recovery and margin expansion. Consolidated revenue grew +8.2% in FY2023 ($5,916M), surged +19.8% in FY2024 ($7,088M), advanced +8.9% in FY2025 ($7,718M), and reached **$8,176M in LTM 3Q26A** (+5.9% vs. FY25A; +7.9% in 9M 2026 YoY per Q3 2026 Form 10-Q). Disciplined cost management and high incremental MIS margins drove GAAP EBIT margins up +1,020 bps from 34.4% in FY2022 to **44.6% in LTM 3Q26A** ($3,644M), GAAP EBITDA margins up +1,010 bps to **50.6%** ($4,140M, retaining $233M of SBC as an expense), and management's Non-GAAP Adjusted Operating Margin to **52.6%** ($4,297M). Levered FCF more than doubled from $1,191M in FY2022 (21.8% margin) to **$2,977M in LTM 3Q26A (36.4% margin)**.")

    # Full Consolidated Income Statement Table (FY22A..FY30E — select 8 cols for crisp fit: FY23A, FY24A, FY25A, LTM3Q26, FY26E, FY27E, FY28E, FY30E)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 12]
    is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY30E"]
    is_spec = [
        ("MIS Revenue", ws_rev, 11, "int"),
        ("MA Revenue", ws_rev, 21, "int"),
        ("Total Consolidated Revenue", ws_is, 5, "int"),
        ("YoY Growth (%)", ws_is, 6, "pct"),
        ("Operating Expenses", ws_is, 7, "int"),
        ("SG&A Expenses", ws_is, 8, "int"),
        ("Depreciation & Amortization", ws_is, 9, "int"),
        ("Restructuring & One-Time", ws_is, 10, "int"),
        ("GAAP Operating Income (EBIT)", ws_is, 12, "int"),
        ("GAAP EBIT Margin (%)", ws_is, 13, "pct"),
        ("Net Interest Expense", ws_is, 15, "int"),
        ("Other Non-Op / Divest. Gains", ws_is, 16, "int"),
        ("Pre-Tax Income (EBT)", ws_is, 17, "int"),
        ("Income Tax Provision", ws_is, 18, "int"),
        ("Net Income Attr. to MCO (GAAP)", ws_is, 22, "int"),
        ("Weighted Avg. Diluted Shares (M)", ws_is, 25, "sh"),
        ("GAAP Diluted EPS ($)", ws_is, 26, "dec"),
        ("Memo: GAAP EBITDA (Retains SBC)", ws_is, 29, "int"),
        ("Memo: GAAP EBITDA Margin (%)", ws_is, 30, "pct"),
        ("Memo: Non-GAAP Adj. Op. Margin (%)", ws_is, 32, "pct"),
        ("Memo: Non-GAAP Adjusted EPS ($)", ws_is, 34, "dec"),
    ]
    is_rows = [[lbl] + [fmt_num(ws.cell(r, c).value, k) for c in is_cols] for lbl, ws, r, k in is_spec]
    add_styled_table(
        doc, is_hdrs, is_rows,
        caption="Table 2 — Moody's Consolidated Income Statement & GAAP/Non-GAAP Reconciliation (FY2023A–FY2030E)",
        source="MCO_Financial_Model_2026-11-28.xlsx (Income Statement & Revenue Model tabs); FY26E–FY30E Base Case [ASSUMPTION].",
        col_widths=[2.04, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62],
        highlight_rows={2, 8, 14, 17, 20}, font_size=7.4
    )

    add_chart(doc, "chart_10_profitability_margins.png",
              "Figure 10 — Margin Expansion: GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted Operating Margin",
              "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_11_segment_margin_comparison.png",
              "Figure 11 — Segment Adjusted Operating Margins: MIS Duopoly vs. MA SaaS Scaling",
              "MCO FY2025 Form 10-K (Tables 168–169) & Q3 2026 Form 10-Q (Table 73).")

    add_sec_banner(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    assump_bullets = [
        "**MIS Revenue Trajectory (+9.1% FY25–FY30E CAGR to $6,378M) [ASSUMPTION]:** FY2026E MIS grows +9.9% ($4,525M, matching high-single-digit guidance) on strong 9M 2026 actuals (+10.3% YoY). FY2027E (+8.6%) reflects a measured 1H 2027 leveraged-finance pause offset by IG/AI debt; FY2028E accelerates to +10.6% as the ~$2.95T global corporate refinancing wall peaks, moderating to +9.1% (FY29E) and +7.6% (FY30E). PPIF (+250 bps tilt) leads on data-center and infrastructure finance.",
        "**MA Revenue Trajectory (+8.3% FY25–FY30E CAGR to $5,357M) [ASSUMPTION]:** Reported FY2026E MA grows +5.6% ($3,799M, matching mid-single-digit reported guidance) due to Banking divestitures (Learning Solutions & Regulatory Solutions, -11.6% reported Banking in FY26E), masking ~8%–9% organic constant-currency growth. Post-divestiture FY2027E–FY2030E MA compounds at 8.5%–9.5% annually, led by Decision Solutions KYC (+11.5%–12.5%) and Insurance/RMS/CAPE (+10%–11%), with MA recurring revenue anchored at 99%.",
        "**Operating Leverage & Cost Discipline [ASSUMPTION]:** Operating expenses step down from 24.4% of revenue (FY26E) to 23.1% (FY30E) and SG&A from 22.8% to 21.5% as restructuring concludes (dropping from 1.6% to 0.5% of revenue) and Brookfield Place HQ consolidation removes duplicate rent. D&A moderates from 6.0% to 5.2% as legacy RMS/BvD intangibles amortize. SBC is modeled conservatively at 2.9% of revenue (never excluded from GAAP EBIT/EBITDA). Consolidated GAAP EBIT margin expands +450 bps from 45.2% (FY26E) to 49.7% (FY30E), lifting GAAP EBITDA margin to 54.9%.",
        "**Taxes, CapEx, Working Capital & Capital Allocation [ASSUMPTION]:** Effective tax rate is held at 24.0% (FY26E guidance midpoint 23%–25%). CapEx peaks at $449M (5.4% of revenue) in FY26E for the 200 Liberty Street HQ build-out (matching ~$450M guidance), normalizing to 3.7%–4.0% in FY28E–FY30E. Upfront MA subscription billing maintains deferred revenue at ~18% of revenue. Moody's deploys $2.2B–$3.0B annually into share repurchases ($2.8B in FY26E vs. up-to-$3.0B guide) alongside +8% annual DPS growth ($4.12 to $5.60), shrinking diluted shares from 179.9M (FY25A) to 158.4M (FY30E) while keeping gross debt flat at ~$7.0B post-2027 Eurobond repayment.",
    ]
    for b in assump_bullets:
        add_bullet_p(doc, b, marker="• ")

    # Cash Flow Summary Table
    cf_spec = [
        ("Consolidated Net Income", 6, "int"),
        ("Depreciation & Amortization", 7, "int"),
        ("Stock-Based Compensation", 8, "int"),
        ("Non-Cash Gains & Working Capital", None, "custom_wc"),
        ("Operating Cash Flow (CFO)", 15, "int"),
        ("Capital Expenditures (CapEx)", 17, "int"),
        ("Levered Free Cash Flow (FCF)", 34, "int"),
        ("FCF Margin (% of Revenue)", 35, "pct"),
        ("Share Repurchases (Treasury)", 24, "int"),
        ("Dividends Paid to MCO Shareholders", 25, "int"),
        ("Ending Cash & Cash Equivalents", 29, "int"),
    ]
    cf_rows = []
    for lbl, r, k in cf_spec:
        if k == "custom_wc":
            vals = [fmt_num(sum(float(ws_cf.cell(rr, c).value or 0) for rr in range(9, 15)), "int") for c in is_cols]
        else:
            vals = [fmt_num(ws_cf.cell(r, c).value, k) for c in is_cols]
        cf_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + is_hdrs[1:], cf_rows,
        caption="Table 3 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2023A–FY2030E)",
        source="MCO_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab); FY26E–FY30E Base Case [ASSUMPTION].",
        col_widths=[2.04, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62],
        highlight_rows={4, 6, 10}, font_size=7.4
    )

    add_chart(doc, "chart_12_cfo_and_fcf_progression.png",
              "Figure 12 — Cash Generation: CFO, Levered Free Cash Flow & FCF Margin (FY2022A–FY2030E)",
              "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_allocation.png",
              "Figure 13 — Capital Allocation (Buybacks, Dividends, CapEx) & Diluted Share Count",
              "MCO FY2024/FY2025 10-K, Q3 2026 10-Q; FY26E–FY30E Base Case [ASSUMPTION].")

    add_sec_banner(doc, "3.3 Scenario Analysis — Bear, Base & Bull Cases (Live Model Toggles)", level=2)
    add_body_p(doc, "Our workbook's single `Case` selector (`Scenarios!C4`) drives all 3 financial statements and DCF valuation simultaneously across three macro/execution regimes:")
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "20%", "4.7%", "$9,717", "$4,994 (51.4%)", "$19.53", "2.50% / 17.0x", "$362.00 (-25.8%)"],
        ["Base Case (Case = 2)", "60%", "8.7%", "$11,735", "$6,443 (54.9%)", "$27.20", "3.25% / 20.5x", "$480.00 (-1.6%)"],
        ["Bull Case (Case = 3)", "20%", "11.7%", "$13,447", "$7,705 (57.3%)", "$34.43", "3.50% / 23.0x", "$582.00 (+19.3%)"],
        ["Prob.-Weighted EV", "100%", "8.5%", "$11,674", "$6,406 (54.7%)", "$27.11", "—", "$476.80 (-2.3%)"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "FY25–30E CAGR", "FY30E Rev", "FY30E EBITDA (%)", "FY30E EPS", "Term. g / Exit", "Target (vs. Px)"],
        sc_tbl_rows, caption="Table 4 — Bear / Base / Bull Scenario Operating & Valuation Comparison [ASSUMPTION]",
        source="MCO_Financial_Model_2026-11-28.xlsx (live Case = 1, 2, 3 toggles; Scenarios & Valuation Summary tabs).",
        col_widths=[1.25, 0.50, 0.85, 0.78, 1.05, 0.72, 0.85, 1.00],
        highlight_rows={1, 3}, font_size=7.8
    )
    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 14 — Bear / Base / Bull Scenario Revenue, EBITDA & Implied Target Price",
              "MCO_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_sec_banner(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    add_sec_banner(doc, "4.1 Gross-Capitalization WACC Build (9.69%)", level=2)
    add_body_p(doc, "We derive Moody's Weighted Average Cost of Capital (**9.69%**) strictly on gross capitalization (`Market Cap E + Total Gross Debt D + Preferred Stock P`, excluding $144M NCI from parent WACC and deducting NCI in the equity bridge). Because the U.S. 10-year Treasury yield has risen to **4.94%** as of November 27, 2026 (FRED DGS10), Moody's discount rate is ~75–100 bps higher than during 2024–2025, creating a meaningful headwind for long-duration DCF present values.")

    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury Yield)", fmt_num(ws_wacc["C7"].value, "pct2"), "FRED DGS10 / Trading Economics as of Nov 27, 2026"],
        ["Normalized Adjusted Equity Beta (β)", f"{ws_wacc['C8'].value:.2f}x", "Between MCO raw 5Y beta (1.30) & SPGI (1.03) given 46% MA mix [ASSUMPTION]"],
        ["Equity Risk Premium (ERP)", fmt_num(ws_wacc["C9"].value, "pct2"), "Damodaran implied U.S. ERP in ~4.9% Rf regime [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", fmt_num(ws_wacc["C10"].value, "pct2"), "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{ws_wacc['C13'].value*100:.2f}% / {ws_wacc['C14'].value*100:.1f}%", "S&P A- / Fitch BBB+ 10Y USD yield (+91 bps spread); FY26 ETR guide midpoint"],
        ["After-Tax Cost of Debt (Kd × (1 - Tax))", fmt_num(ws_wacc["C15"].value, "pct2"), "Tax-effected marginal cost of debt"],
        ["Gross Capitalization Weights (E / D / P)", f"{ws_wacc['C23'].value*100:.2f}% / {ws_wacc['C24'].value*100:.2f}% / 0.00%", f"E=${ws_wacc['C19'].value:,.0f}M, D=${ws_wacc['C20'].value:,.0f}M, P=$0M (Sum = 100.00%)"],
        ["Weighted Average Cost of Capital (WACC)", fmt_num(ws_wacc["C30"].value, "pct2"), "Single workbook source of WACC (WACC!C30 -> DCF!C19)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        caption="Table 5 — Gross-Capitalization WACC Build (As of November 27, 2026)",
        source="MCO_Financial_Model_2026-11-28.xlsx (WACC tab), FRED DGS10, Yahoo Finance, Q3 2026 Form 10-Q.",
        col_widths=[2.45, 1.35, 3.20], highlight_rows={3, 5, 7}, font_size=8.1
    )

    add_sec_banner(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Diagnostic Disclosure", level=2)
    add_body_p(doc, "Our 5-year DCF (`FY2026E–FY2030E`) pulls explicit operating cash flows live from the 3-statement model, retaining Stock-Based Compensation as a real economic expense and excluding ASC 842 operating lease liabilities ($581M) from EV debt since lease rent is expensed in UFCF. Explicit UFCFs are discounted using the **mid-year convention (`t - 0.5`)**, Perpetuity Growth Terminal Value (`g = 3.25%`) is discounted consistently at **mid-year `N - 0.5` (`4.5` years)**, and Exit Multiple Terminal Value (`20.5x FY30E GAAP EBITDA`) is discounted strictly at **end-of-year `N` (`5.0` years)**.")

    ufcf_hdrs = ["DCF Explicit UFCF Build ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    ufcf_spec = [
        ("Revenue", 25, "usd"),
        ("GAAP Operating Income (EBIT — Retains SBC)", 26, "usd"),
        ("Less: Unlevered Cash Taxes (24.0%)", 28, "usd"),
        ("NOPAT (EBIAT)", 29, "usd"),
        ("Plus: Depreciation & Amortization", 30, "usd"),
        ("Less: Capital Expenditures", 31, "usd"),
        ("Plus/(Less): Working Capital Cash Flow", 32, "usd"),
        ("Unlevered Free Cash Flow (UFCF)", 33, "usd"),
        ("Memo: GAAP EBITDA (Retains SBC)", 34, "usd"),
        ("Mid-Year Discount Period (Years)", 35, "sh"),
        ("Present Value of Explicit UFCF (9.69% WACC)", 37, "usd"),
    ]
    ufcf_rows = [[lbl] + [fmt_num(ws_dcf.cell(r, c).value, k) for c in range(3, 8)] for lbl, r, k in ufcf_spec]
    add_styled_table(
        doc, ufcf_hdrs, ufcf_rows,
        caption="Table 6 — Base Case 5-Year Explicit Unlevered Free Cash Flow Projections ($M) [ASSUMPTION]",
        source="MCO_Financial_Model_2026-11-28.xlsx (DCF tab). Sum of Explicit UFCF PVs = $14,845M.",
        col_widths=[2.50, 0.90, 0.90, 0.90, 0.90, 0.90],
        highlight_rows={3, 7, 10}, font_size=8.0
    )

    bridge_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E)", fmt_num(ws_dcf["C41"].value, "usd"), fmt_num(ws_dcf["D41"].value, "usd")],
        ["Undiscounted Terminal Value", fmt_num(ws_dcf["C42"].value, "usd"), fmt_num(ws_dcf["D42"].value, "usd")],
        ["PV of Terminal Value (Perp N-0.5 | Exit EOY N)", fmt_num(ws_dcf["C43"].value, "usd"), fmt_num(ws_dcf["D43"].value, "usd")],
        ["Implied Enterprise Value (EV)", fmt_num(ws_dcf["C44"].value, "usd"), fmt_num(ws_dcf["D44"].value, "usd")],
        ["Terminal Value % of EV (Diagnostic Check)", fmt_num(ws_dcf["C45"].value, "pct"), fmt_num(ws_dcf["D45"].value, "pct")],
        ["Less: Total Gross Debt (3Q26 Carrying)", fmt_num(ws_dcf["C46"].value, "usd"), fmt_num(ws_dcf["D46"].value, "usd")],
        ["Less: Preferred Stock ($0) & NCI (-$144M)", fmt_num(ws_dcf["C47"].value, "usd"), fmt_num(ws_dcf["D47"].value, "usd")],
        ["Plus: Cash/ST Inv ($1,621M) & Affiliates ($489M)", fmt_num(ws_dcf["C48"].value, "usd"), fmt_num(ws_dcf["D48"].value, "usd")],
        ["Implied Equity Value ($M)", fmt_num(ws_dcf["C49"].value, "usd"), fmt_num(ws_dcf["D49"].value, "usd")],
        ["TSM Diluted Shares (172.42M + 1.40M RSU + 0.21M Opt)", "174.03M", "174.03M"],
        ["Implied Share Price ($/share)", fmt_num(ws_dcf["C50"].value, "dec"), fmt_num(ws_dcf["D50"].value, "dec")],
        ["Implied Upside / (Downside) vs. $487.94", fmt_num(ws_dcf["C51"].value, "pct"), fmt_num(ws_dcf["D51"].value, "pct")],
    ]
    add_styled_table(
        doc, ["Enterprise-to-Equity Valuation Bridge", "Perpetuity (g = 3.25%)", "Exit Multiple (20.5x)"], bridge_rows,
        caption="Table 7 — DCF Terminal Value & Full Equity Bridge (Q3 2026 10-Q Anchor)",
        source="MCO_Financial_Model_2026-11-28.xlsx (DCF tab); Q3 2026 Form 10-Q Balance Sheet & Table 60.",
        col_widths=[3.40, 1.80, 1.80], highlight_rows={3, 8, 10}, font_size=8.2
    )

    add_body_p(doc, "**Terminal Value Concentration Diagnostic Disclosure:** Under our Perpetuity Growth method, PV of Terminal Value equals **76.6% of EV** (above the 50%–70% mature-company benchmark). We intentionally retain our fundamental WACC (9.69%) and disciplined `g = 3.25%` rather than manipulating assumptions to clear a diagnostic threshold. For a high-ROIC, asset-light compounder growing UFCF at 11% annually through Year 5, a 5-year explicit window capped at 3.25% perpetual growth implies an exit multiple of just **11.4x FY30E EBITDA** — well below Moody's 15-year historical trading band (18x–24x). Consequently, we pair Perpetuity DCF ($335.67, 25% weight) with Exit Multiple DCF ($534.83 at 20.5x FY30E EBITDA, 35% weight) and Trading Comparables ($509–$531, 40% combined weight).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 28 — DCF Sensitivity 5x5 Heatmap: WACC vs. Terminal Growth Rate ($/share)",
              "MCO_Financial_Model_2026-11-28.xlsx (DCF!B56:G61 live SUMPRODUCT grid). Center = Base Case ($335.67).")
    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 29 — DCF Enterprise-to-Equity Value Bridge (Perpetuity vs. Exit Multiple)",
              "MCO_Financial_Model_2026-11-28.xlsx (DCF tab).")

    add_sec_banner(doc, "4.3 Comparable Company Analysis (7 Ratings & Financial Data Peers)", level=2)
    comp_hdrs = ["Company", "Ticker", "Price", "MCap ($M)", "EV ($M)", "LTM Rev", "EBITDA%", "RevG%", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 13)) + list(range(14, 19)) + [20]:
        nm = str(ws_cm.cell(r, 2).value)
        tk = str(ws_cm.cell(r, 3).value or "")
        px = fmt_num(ws_cm.cell(r, 4).value, "dec") if isinstance(ws_cm.cell(r, 4).value, (int, float)) else ""
        mc = fmt_num(ws_cm.cell(r, 5).value, "int")
        ev = fmt_num(ws_cm.cell(r, 7).value, "int")
        rv = fmt_num(ws_cm.cell(r, 8).value, "int")
        em = fmt_num(ws_cm.cell(r, 10).value, "pct")
        rg = fmt_num(ws_cm.cell(r, 11).value, "pct")
        er = fmt_num(ws_cm.cell(r, 12).value, "mult")
        ee = fmt_num(ws_cm.cell(r, 13).value, "mult")
        fp = fmt_num(ws_cm.cell(r, 14).value, "mult")
        comp_rows.append([nm[:23], tk, px, mc, ev, rv, em, rg, er, ee, fp])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        caption="Table 8 — Comparable Company Trading Multiples & Statistical Summary (As of November 27, 2026)",
        source="Yahoo Finance (Nov 27, 2026); MCO row linked live to MCO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).",
        col_widths=[1.48, 0.45, 0.56, 0.65, 0.65, 0.60, 0.56, 0.52, 0.50, 0.54, 0.49],
        highlight_rows={9, 12}, font_size=7.0
    )
    add_body_p(doc, "Moody's trades at **21.7x LTM GAAP EBITDA** (full-bridge EV $89.9B / $4,140M EBITDA) and **25.4x FY27E Adjusted EPS ($19.22)** — a premium to the 7-peer median (14.1x EV/EBITDA, 19.6x Forward P/E) that is economically justified by MCO's top-decile 50.6% EBITDA margin (vs. 36.3% peer median) and duopoly ratings moat. Relative to wide-moat peers SPGI (17.9x EBITDA, 22.9x Fwd P/E), VRSK (19.6x EBITDA, 23.4x Fwd P/E), and MSCI (25.9x EBITDA, 28.4x Fwd P/E), applying **20.5x FY27E EBITDA** implies **$531.11/share** (`$462.87–$585.70`) and **26.5x FY27E Adjusted EPS** implies **$509.22/share** (`$441.96–$557.26`).")

    add_chart(doc, "chart_31_peer_valuation_multiples.png",
              "Figure 31 — Peer Valuation Multiples Benchmark: EV / LTM EBITDA & Forward P/E",
              "Yahoo Finance (Nov 27, 2026) & MCO_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")

    add_sec_banner(doc, "4.4 Valuation Summary, Football Field & Catalysts", level=2)
    val_rows = []
    for r in [7, 8, 9, 10, 11, 12]:
        val_rows.append([
            str(ws_val.cell(r, 2).value),
            fmt_num(ws_val.cell(r, 3).value, "dec"),
            fmt_num(ws_val.cell(r, 4).value, "dec"),
            fmt_num(ws_val.cell(r, 5).value, "dec"),
            fmt_num(ws_val.cell(r, 6).value, "pct"),
            fmt_num(ws_val.cell(r, 7).value, "dec"),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base"],
        val_rows, caption="Table 9 — Blended 12-Month Target Price Reconciliation (Rating: HOLD)",
        source="MCO_Financial_Model_2026-11-28.xlsx (Valuation Summary tab). Rounded 12M Target = $480.00 (-1.6% vs. $487.94). Precedent M&A = 0% weight (M&A unlikely).",
        col_widths=[2.75, 0.85, 0.85, 0.85, 0.75, 0.95],
        highlight_rows={5}, font_size=8.1
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 32 — Moody's Corporation (NYSE: MCO) Valuation Football Field",
              "MCO_Financial_Model_2026-11-28.xlsx (Valuation Summary tab).")

    add_body_p(doc, "**Upcoming Catalysts (Next 12 Months):** (1) **Q4 2026 Earnings & Initial FY2027 Guidance (Feb 2027)** testing MIS refinancing-wall conversion and MA 8%–9% organic ARR durability; (2) **Fed & ECB Policy Rate Path (1H 2027)** — every 50 bps drop in 10Y Treasury yields lifts DCF fair value by ~$35–$45/share; (3) **Private Credit & AI Infrastructure Bond Volumes (2027)** as hyperscaler capex nears $1T; and (4) **MA Margin Progression & Brookfield Place HQ Consolidation (2027)** removing duplicative rent.")

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_sec_banner(doc, "Appendix A: Consolidated Balance Sheet & Debt Maturity Profile", level=1)

    bs_spec = [
        ("Cash & Cash Equivalents", 6),
        ("Short-Term Investments", 7),
        ("Accounts Receivable, Net", 8),
        ("Other Current Assets", 9),
        ("Total Current Assets", 10),
        ("Property & Equipment, Net", 11),
        ("Operating Lease ROU Assets", 12),
        ("Goodwill", 13),
        ("Intangible Assets, Net", 14),
        ("DTA & Other Non-Current Assets", 15),
        ("TOTAL ASSETS", 16),
        ("Accounts Payable & Accrued Liab.", 19),
        ("Current Portion of Long-Term Debt", 20),
        ("Deferred Revenue (Current)", 21),
        ("Total Current Liabilities", 23),
        ("Long-Term Debt", 24),
        ("Operating Lease & Other LT Liab.", None),
        ("TOTAL LIABILITIES", 27),
        ("Total Moody's Shareholders' Equity", 34),
        ("Noncontrolling Interests", 35),
        ("TOTAL LIAB. & EQUITY", 37),
        ("Balance Check (Assets - L&E)", 38),
    ]
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY30E"]
    bs_rows = []
    for lbl, r in bs_spec:
        if r is None:
            vals = [fmt_num(float(ws_bs.cell(25, c).value) + float(ws_bs.cell(26, c).value), "int") for c in is_cols]
        else:
            vals = [fmt_num(ws_bs.cell(r, c).value, "int") for c in is_cols]
        bs_rows.append([lbl] + vals)
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        caption="Table A1 — Consolidated Balance Sheet (FY2023A–FY2030E; Balance Check = $0 Every Period)",
        source="MCO_Financial_Model_2026-11-28.xlsx (Balance Sheet tab); Q3 2026 Form 10-Q (as of Sep 30, 2026).",
        col_widths=[2.04, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62, 0.62],
        highlight_rows={4, 10, 17, 20, 21}, font_size=7.4
    )

    add_chart(doc, "chart_26_debt_maturity_schedule.png",
              "Figure 26 — Senior Notes Maturity Wall ($7,120M 3Q26 Principal + Nov 2026 €500M 2033 Notes)",
              "MCO Q3 2026 Form 10-Q (Table 64, Sep 30, 2026) & Form 8-K (filed Nov 13, 2026).")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_sec_banner(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("SEC Form 10-K (FY2025, filed Feb 18, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000162828026009136/mco-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026 ended Sep 30, 2026; filed Oct 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000162828026066731/mco-20260930.htm"),
        ("SEC Definitive Proxy Statement DEF 14A (2026, filed Mar 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000105955626000019/mco-20260304.htm"),
        ("SEC Form 8-K — Q3 2026 Earnings Release Exhibit 99.1 (Oct 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000162828026066594/a3q26earningsrelease.htm"),
        ("SEC Form 8-K — Q4 & FY2025 Earnings Release Exhibit 99.1 (Feb 18, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000162828026008788/a4q25earningsrelease.htm"),
        ("SEC Form 8-K — €500M 4.125% Senior Notes Due 2033 (Nov 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1059556/000162828026073528/mco-20261109.htm"),
        ("SEC Form 10-K (FY2024 historicals, filed Feb 14, 2025)", "https://www.sec.gov/Archives/edgar/data/1059556/000105955625000025/mco-20241231.htm"),
        ("Moody's Investor Relations — Executive Management & Governance (Nov 2026)", "https://ir.moodys.com/corporate-governance/executive-management/default.aspx"),
        ("Moody's 2025 Annual Report & Chairman/CEO Letters (Mar 13, 2026)", "https://s203.q4cdn.com/694693571/files/doc_financials/2025/Annual/MOODYS-CORP_AR_BOOKMARK_2026_V1-Reduced.pdf"),
        ("Moody's Press Releases — AI Connected Intelligence, Allvue, MSCI, CAPE Analytics", "https://www.moodys.com/web/en/us/media-relations/press-releases.html"),
        ("FRED DGS10 — U.S. 10-Year Treasury Yield (4.94% as of Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
        ("Fitch Ratings — Moody's Corporation IDR Affirmed BBB+ / Stable (Jul 10, 2026)", "https://www.fitchratings.com/entity/moody-corporation-92566311"),
        ("OECD Global Debt Report 2026 (Mar 4, 2026)", "https://www.oecd.org/en/publications/global-debt-report-2026_e9d80efd-en/full-report/sovereign-borrowing-outlook_4470147b.html"),
        ("Moody's Insights — U.S. Corporate Default Risk & Private Credit AUM (Apr 15, 2026)", "https://www.moodys.com/web/en/us/insights/data-stories/us-corporate-default-risk-in-2026.html"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.2)
        b_r = p.add_run("• ")
        b_r.font.name = FONT_NAME
        b_r.font.size = Pt(8.8)
        b_r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body_p(doc, "Market Data Note: Closing prices, 52-week ranges, peer trading multiples, and 2-year daily price series sourced via Yahoo Finance (yfinance) as of November 27, 2026 close.", size=8.3)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_sec_banner(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon as published institutional research.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security (including Moody's Corporation common stock or debt securities). Investors must perform independent due diligence and consult qualified financial advisors before making investment decisions.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions Notice:** All historical financial statements, segment disclosures, balance sheet balances, and governance details are sourced directly from primary SEC EDGAR filings cited in Appendix B. GAAP metrics (EBIT, GAAP EBITDA retaining SBC as a real economic expense, GAAP Net Income, GAAP EPS) are explicitly separated from management-defined Non-GAAP Adjusted Operating Income and Adjusted Diluted EPS throughout this report. All forward financial projections, scenario probabilities, WACC parameters, and TAM estimates represent illustrative internal draft assumptions ([ASSUMPTION]) subject to human analyst review. Any metric not disclosed in primary filings (such as SaaS customer cohort LTV/CAC) is omitted or tagged [UNSOURCED].",
        "**Rating Scale Definition:** Standardized 12-month total expected return thresholds — Buy: >= +15.0%; Hold: -10.0% to +15.0%; Sell: <= -10.0%.",
        "**Analyst Sign-Off & Review Block:** Lead Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: November 28, 2026.",
    ]
    for d_txt in disclosures:
        add_body_p(doc, d_txt, space_after=4.0, size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:,.1f} KB)")


if __name__ == "__main__":
    main()
