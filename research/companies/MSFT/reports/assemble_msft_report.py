#!/usr/bin/env python3
"""
Task 5 — Institutional Initiating Coverage Report Assembly Script (.docx)
Microsoft Corporation (NASDAQ: MSFT) — As of 2026-11-28
Reads reconciled cached values from MSFT_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim in clean Word styles, embeds all 23 300-DPI PNG charts
at <= 6.0" width, inserts clickable hyperlinks, TOC field, page numbers, and mandatory
Disclosures & Important Disclaimers appendix.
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

MODEL_PATH = Path("research/companies/MSFT/models/MSFT_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/MSFT/reports/MSFT_Research_Document_2026-11-28.md")
VAL_MD = Path("research/companies/MSFT/reports/MSFT_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/MSFT/reports/charts")
OUT_DOCX = Path("research/companies/MSFT/reports/MSFT_Initiation_Report_2026-11-28.docx")

NAVY_HEX = "1F4E79"
HEADER_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str):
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


def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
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


def add_banner(doc, text: str, bg_hex=NAVY_HEX, font_size=11):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(6.9)
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.9)
    shade_cell(cell, bg_hex)
    set_cell_margins(cell, top=65, bottom=65, left=110, right=110)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(font_size)
    r.font.color.rgb = RGB_WHITE
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(3)


def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.color.rgb = RGB_NAVY
        r.bold = True
    return p


def add_rich_paragraph(doc, text: str, space_after=4, font_size=9.5, left_indent=0.0):
    """Parse **bold** and *italic* cleanly without leaving raw markdown tokens."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent > 0:
        p.paragraph_format.left_indent = Inches(left_indent)
    # Remove any backticks cleanly
    clean = text.replace("`", "")
    # Split on **bold** segments
    tokens = re.split(r"(\*\*.*?\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK
        else:
            # Handle *italic* inside non-bold
            sub_toks = re.split(r"(\*[^\*]+?\*)", tok)
            for st in sub_toks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(st)
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.color.rgb = RGB_DARK
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8)
    sr.font.color.rgb = RGB_GREY


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, total_rows=None, source=None, font_size=8.2):
    bold_rows = set(bold_rows or [])
    total_rows = set(total_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths:
            cell.width = Inches(col_widths[j])
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = TOTAL_HEX if is_tot else (LIGHT_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_bld
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(7)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8)
        sr.font.color.rgb = RGB_GREY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def parse_md_sections(md_path: Path):
    """Parse Task 1 markdown into ordered dict of {section_num: (title, lines)}."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections = {}
    cur_key = None
    cur_title = ""
    cur_lines = []
    for line in lines:
        m = re.match(r"^##\s+(\d+)\.\s+(.*)$", line.strip())
        if m:
            if cur_key is not None:
                sections[cur_key] = (cur_title, cur_lines)
            cur_key = int(m.group(1))
            cur_title = m.group(2).strip()
            cur_lines = []
        elif cur_key is not None:
            if line.strip().startswith("===="):
                continue
            cur_lines.append(line)
    if cur_key is not None:
        sections[cur_key] = (cur_title, cur_lines)
    return sections


def render_md_lines(doc, lines):
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly into python-docx."""
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        if raw.startswith("### "):
            add_h2(doc, raw[4:].strip())
            i += 1
            continue
        # Markdown table block
        if raw.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in raw.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "") for c in lines[i].strip().strip("|").split("|")]
                trows.append(vals)
                i += 1
            widths = [6.9 / len(hdrs)] * len(hdrs)
            if len(hdrs) >= 4:
                widths = [1.5] + [(6.9 - 1.5) / (len(hdrs) - 1)] * (len(hdrs) - 1)
            add_styled_table(doc, hdrs, trows, col_widths=widths, font_size=7.8)
            continue
        # Bullet or numbered list
        if raw.startswith("- ") or raw.startswith("• "):
            add_rich_paragraph(doc, "•  " + raw[2:].strip(), space_after=3, font_size=9.3, left_indent=0.18)
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", raw)
        if m_num:
            add_rich_paragraph(doc, f"{m_num.group(1)}.  {m_num.group(2).strip()}", space_after=3.5, font_size=9.3, left_indent=0.15)
            i += 1
            continue
        # Normal prose paragraph
        add_rich_paragraph(doc, raw, space_after=4.5, font_size=9.5)
        i += 1


def fmt_m(v):
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_pct(v, d=1):
    return f"{v*100:.{d}f}%"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cmp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    cur_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C12"].value)
    unrnd_tgt = float(ws_val["C11"].value)
    upside = float(ws_val["G12"].value)
    rating = str(ws_val["E12"].value).upper()
    mkt_cap_b = float(ws_dcf["C14"].value) / 1000.0
    ev_b = float(ws_cmp["F20"].value)
    wacc_v = float(ws_wacc["C30"].value)
    g_v = float(ws_dcf["C51"].value)
    dcf_perp = float(ws_dcf["C64"].value)
    dcf_exit = float(ws_dcf["C75"].value)
    tv_pct = float(ws_dcf["C69"].value)

    sections_t1 = parse_md_sections(RESEARCH_MD)

    doc = Document()
    # Page setup: Letter, 0.8" left/right margins (6.9" printable width; charts <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.80)
        sec.right_margin = Inches(0.80)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Microsoft Corporation (NASDAQ: MSFT)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_GREY

        # Running Footer with Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Initiating Coverage: MSFT (2026-11-28)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = RGB_GREY
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = RGB_GREY
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    add_banner(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg_hex=RED_HEX, font_size=9.5)
    add_banner(doc, "INITIATING COVERAGE  |  Microsoft Corporation (NASDAQ: MSFT)  |  November 28, 2026", bg_hex=NAVY_HEX, font_size=12.5)

    # Two-column layout table: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    c_left.width = Inches(2.55)
    c_right.width = Inches(4.35)
    shade_cell(c_left, LIGHT_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=90, right=90)
    set_cell_margins(c_right, top=20, bottom=20, left=60, right=20)

    # Left Rating Box
    p_rat = c_left.paragraphs[0]
    p_rat.paragraph_format.space_after = Pt(4)
    r_rb = p_rat.add_run(f"Rating: {rating}\n")
    r_rb.bold = True
    r_rb.font.name = "Calibri"
    r_rb.font.size = Pt(14)
    r_rb.font.color.rgb = RGB_NAVY

    metrics_box = [
        ("Price (2026-11-27):", f"${cur_px:.2f} (IBIS: €449.40)"),
        ("12M Price Target:", f"${tgt_px:.2f} ({upside*100:+.1f}%)"),
        ("Dividend Yield:", "0.80% ($3.92/sh)"),
        ("52-Week Range:", "$347.87 – $558.07"),
        ("Market Cap (Dil.):", f"${mkt_cap_b:,.1f}B"),
        ("Enterprise Value:", f"${ev_b:,.1f}B"),
        ("FY2027E EV/EBITDA:", f"{float(ws_cmp['N20'].value):.1f}x"),
        ("NTM GAAP P/E:", f"{float(ws_cmp['O20'].value):.1f}x"),
        ("Fiscal Year End:", "June 30 (Q1 FY27 Latest)"),
    ]
    for k, v in metrics_box:
        pm = c_left.add_paragraph()
        pm.paragraph_format.space_before = Pt(0)
        pm.paragraph_format.space_after = Pt(1.8)
        rk = pm.add_run(f"{k} ")
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.3)
        rk.font.color.rgb = RGB_DARK
        rv = pm.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.3)
        rv.font.color.rgb = RGB_NAVY if "Target" in k else RGB_DARK

    # Analyst review block inside left cell
    pa = c_left.add_paragraph()
    pa.paragraph_format.space_before = Pt(5)
    pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-28\nStatus: DRAFT — INTERNAL REVIEW")
    ra.italic = True
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.6)
    ra.font.color.rgb = RGB_GREY

    # Right Figure 1 Stock Chart
    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_after = Pt(2)
    rrc = pr_cap.add_run("Figure 1 - MSFT 24-Month Stock Price vs. S&P 500 & Nasdaq-100")
    rrc.bold = True
    rrc.font.name = "Calibri"
    rrc.font.size = Pt(8.5)
    rrc.font.color.rgb = RGB_NAVY
    pr_img = c_right.add_paragraph()
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.20))
    pr_src = c_right.add_paragraph()
    pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Source: Yahoo Finance (2024-11-29 to 2026-11-27); company filings.")
    rs1.italic = True
    rs1.font.name = "Calibri"
    rs1.font.size = Pt(7.3)
    rs1.font.color.rgb = RGB_GREY

    # Headline Bar
    p_sp0 = doc.add_paragraph()
    p_sp0.paragraph_format.space_after = Pt(3)
    add_banner(doc, f"INITIATING COVERAGE — {rating} ($535 PT, +8.6%)  |  AI Cloud Scale Unmatched, But Peak $159B/Yr CapEx & 9.51% WACC Cap Near-Term Upside", bg_hex=NAVY_HEX, font_size=9.5)

    # 4 Quantified Page 1 Thesis Bullets
    p1_bullets = [
        "**■ Initiating at HOLD with a $535 12M Target Price (+8.6% upside vs. $492.85).** Microsoft is executing brilliantly across its AI and cloud stack — Q1 FY2027 revenue grew 18.8% YoY to $92.3B, newly disclosed standalone Azure surged 48.2% YoY to $33.2B (>$132B run rate), and Commercial RPO expanded 73% YoY to $677B. Yet at a $3.66T market cap, 4.94% 10Y Treasury yields (9.51% WACC), and peak FY27E–FY28E cash CapEx (~$159B/yr), risk/reward is balanced until FCF conversion visibly inflects.",
        "**■ September 2026 Realignment & Multi-Layer AI Monetization Drive 15.6% 5Y Revenue CAGR [ASSUMPTION].** Consolidating into Agents & Infra (83.2% of Q1 revenue, 52.8% EBIT margin) and Devices & Consumer highlights Azure AI Foundry (>120K customers, >3x YoY) and Microsoft 365 Copilot (>30M paid seats in Q4 FY26 plus >75% QoQ growth in usage-based Copilot Credit customers). Disciplined OpEx leverage (+6.2% YoY in Q1) expands GAAP EBIT margins from 46.8% (FY26A) toward 50.3% (FY31E) despite GPU depreciation.",
        "**■ Peak AI Infrastructure Intensity Compresses Near-Term FCF & Elevates Counterparty Watch Items.** Cash CapEx jumped from $44.5B (FY24A) to $115.9B (FY26A) and $39.4B in Q1 FY27 (67.9% of CFO), pushing LTM FCF margin to 17.3% alongside $71.0B in finance lease liabilities and $35.7B in server-component supplier receivables. Meanwhile, OpenAI accounted for $24.1B (7.3%) of FY26 revenue and $10.0B (10.8%) of Q1 FY27 revenue ($7.2B AR) even as the April 2026 amendment ended cloud/IP exclusivity.",
        "**■ Valuation Reconciliation: Conservative Intrinsic Floor ($462) Meets Relative Quality Support ($548–$612).** Our $535 target blends 40% DCF Perpetuity Growth ($461.79; WACC 9.51%, g 3.00%, SBC expensed), 20% DCF Exit Multiple ($611.56; 14.0x FY31E EBITDA), 20% EV/FY27E EBITDA Comps ($585.76 at 17.7x Peer 75th), and 20% NTM P/E Comps ($548.38 at 24.8x). Note: ~24% OpenAI equity stake is carried at conservative $12.4B book value (vs. ~$120B+ implied private value, ~+$14/sh unmodeled optionality).",
    ]
    for b in p1_bullets:
        add_rich_paragraph(doc, b, space_after=3.2, font_size=8.6)

    # Bottom Page 1 Financial & Valuation Summary Table (FY24A–FY28E)
    p1_cols = ["D", "E", "F", "H", "I"]
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(float(ws_is[f"{c}6"].value)) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(float(ws_is[f"{c}7"].value)) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(float(ws_is[f"{c}10"].value)) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(float(ws_is[f"{c}15"].value)) for c in p1_cols],
        ["GAAP EBITDA ($M; SBC Expensed)"] + [fmt_m(float(ws_is[f"{c}17"].value)) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [f"${float(ws_is[f'{c}28'].value):.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(float(ws_cf[f"{c}31"].value)) for c in p1_cols],
        ["P/E at Current Price ($492.85)"] + [f"{cur_px / float(ws_is[f'{c}28'].value):.1f}x" for c in p1_cols],
        ["EV / EBITDA at Current EV ($3,703B)"] + [f"{(ev_b*1000) / float(ws_is[f'{c}17'].value):.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.65, 0.85, 0.85, 0.85, 0.85, 0.85],
        bold_rows=[0, 4, 5, 6],
        source="Microsoft FY2024 & FY2026 Form 10-K, Q1 FY2027 Form 10-Q; internal draft model [ASSUMPTION]. US GAAP basis (SBC expensed).",
        font_size=7.9,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    p_tnote = doc.add_paragraph()
    rt_n = p_tnote.add_run("Note: Page numbers update automatically upon PDF rendering / field update in Microsoft Word or LibreOffice Writer.")
    rt_n.italic = True
    rt_n.font.size = Pt(8)
    rt_n.font.color.rgb = RGB_GREY

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis & Key Investment Risks")
    add_h2(doc, "1.1 Core Investment Thesis — World-Class AI Platform Priced Near Fair Value")
    thesis_pillars = [
        "**Pillar 1 — Standalone Azure Inflection Backed by $677B Commercial RPO:** Microsoft's September 2026 segment realignment revealed standalone Azure revenue for the first time: $33,165M in Q1 FY2027 (+48.2% YoY), exceeding a $132B annualized run rate after crossing $100B in FY2026, with management guiding Q2 FY2027 Azure growth to 49%–50% in constant currency (Q1 FY2027 Form 10-Q, Note 16). Commercial RPO surged 73% YoY to $677B (weighted-average duration 2.3 years), providing multi-year revenue visibility unmatched across global technology.",
        "**Pillar 2 — Multi-Layered AI Monetization Transitioning from Per-Seat to Hybrid Consumption:** Beyond GPU infrastructure, Microsoft monetizes AI across Azure AI Foundry (>120,000 customers, revenue >3x YoY), GitHub (autonomous agents opening >1/3 of pull requests; Advanced Security >50% YoY), and Microsoft 365 Copilot (>30M paid seats as of Q4 FY2026 across ~450M commercial seats, <7% penetration). Crucially, Microsoft is proactively hedging seat-count disruption via premium E7 bundles and usage-based Copilot Credits (paying customers up >75% QoQ in Q1 FY2027).",
        "**Pillar 3 — Unrivaled Operating Leverage Absorbs Rising GPU Depreciation:** Despite D&A jumping 44.2% YoY in Q1 FY2027 to $11.7B and gross margin compressing 126 bps YoY to 67.8%, strict operating expense discipline (+6.2% YoY OpEx against +18.8% revenue growth) drove GAAP operating margin to a record 49.8%. We project GAAP EBIT margins expanding from 46.8% (FY2026A) to 50.3% (FY2031E) [ASSUMPTION], cushioning near-term infrastructure drag.",
        "**Pillar 4 — Why HOLD (Not Buy) Today: Peak Capital Intensity & 9.51% WACC Cap Near-Term Upside:** Cash CapEx reached $115.9B in FY2026 (34.9% of revenue) and $39.4B in Q1 FY2027 (67.9% of CFO), with total FY2027 CapEx tracking ~$170B–$175B inclusive of finance leases. Combined with 4.94% 10-Year US Treasury yields (9.51% gross-capitalization WACC), our Base Perpetuity DCF yields $461.79 (-6.3%), balancing stronger Exit-Multiple ($611.56) and Comps ($548–$586) signals into a $535.00 12M Price Target (+8.6%, HOLD).",
    ]
    for tp in thesis_pillars:
        add_rich_paragraph(doc, tp, space_after=4.5, font_size=9.5)

    add_chart(doc, "chart_07_commercial_rpo_and_openai.png",
              "Figure 2 - Commercial RPO Backlog ($677B) & OpenAI Related-Party Exposure (Q1 FY2027)",
              "Microsoft FY2026 Form 10-K (Note 1) & Q1 FY2027 Form 10-Q (Notes 1 & 11).", 5.9)

    add_h2(doc, "1.2 Comprehensive Investment Risk Assessment (12 Categorized Risks)")
    if 9 in sections_t1:
        render_md_lines(doc, sections_t1[9][1])

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview & Business Analysis (Company 101)")

    # 2.1 Overview
    add_h2(doc, "2.1 Company Overview & Business Model")
    render_md_lines(doc, sections_t1[1][1])
    add_chart(doc, "chart_05_q1_fy27_realignment_azure.png",
              "Figure 3 - September 2026 Segment Realignment: Standalone Azure Surges +48.2% YoY in Q1 FY2027",
              "Microsoft Q1 FY2027 Form 10-Q (filed 2026-10-28), Note 16.", 5.9)

    # 2.2 History
    add_h2(doc, "2.2 Company History, Strategic Evolution & OpenAI Partnership Reset")
    render_md_lines(doc, sections_t1[2][1])

    # 2.3 Management & Governance
    add_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_lines(doc, sections_t1[3][1])
    add_chart(doc, "chart_20_workforce_and_ownership.png",
              "Figure 4 - Global Workforce Distribution (223,000 FTEs) & Beneficial Ownership Structure",
              "Microsoft FY2026 Form 10-K (Item 1) & 2026 Definitive Proxy Statement (DEF 14A, filed 2026-10-21).", 5.9)

    # 2.4 Products & Services
    add_h2(doc, "2.4 Products, Technology Stack & Monetization")
    render_md_lines(doc, sections_t1[4][1])
    add_chart(doc, "chart_06_product_disaggregation_mix.png",
              "Figure 5 - Disaggregated Product Portfolio Revenue Evolution (FY2024A → FY2026A → FY2031E)",
              "Microsoft FY2026 Form 10-K (Note 21); internal Base Case draft model [ASSUMPTION].", 5.9)

    # 2.5 Customers & GTM
    add_h2(doc, "2.5 Customers & Go-to-Market Execution")
    render_md_lines(doc, sections_t1[5][1])

    # 2.6 Industry Overview, Competitive Landscape & TAM
    doc.add_page_break()
    add_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity")
    add_h2(doc, "3.1 Industry Overview & Cloud/AI Supercycle")
    render_md_lines(doc, sections_t1[6][1])
    add_chart(doc, "chart_15_cloud_market_share_benchmark.png",
              "Figure 6 - Global Cloud Infrastructure Market Share (Q3 CY2026) & Multi-Layer TAM Expansion",
              "Synergy Research Group Q3 CY2026 report (Oct 29, 2026); Gartner/IDC & analyst synthesis [ASSUMPTION].", 5.9)

    add_h2(doc, "3.2 Competitive Landscape & Moat Assessment")
    render_md_lines(doc, sections_t1[7][1])

    add_h2(doc, "3.3 Total Addressable Market (TAM) & Penetration Runway")
    render_md_lines(doc, sections_t1[8][1])

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Financial Analysis, Projection Assumptions & Scenarios")

    add_h2(doc, "4.1 Historical Financial Performance (FY2022A–LTM Q1 FY2027A)")
    add_rich_paragraph(
        doc,
        "Over the four-year period from FY2022A through FY2026A, Microsoft expanded consolidated revenue from $198,270M to $331,839M (13.7% CAGR), accelerating to +17.8% YoY in FY2026A and +18.8% YoY in Q1 FY2027A ($346,445M LTM). GAAP operating income nearly doubled from $83,383M (42.1% margin) in FY2022A to $155,237M (46.8% margin) in FY2026A and $163,191M (47.1% margin) LTM Q1 FY2027A, reflecting exceptional commercial cloud scale and disciplined operating expense management. GAAP net income reached $133,749M ($17.95 diluted EPS) in FY2026A — aided by $6.5B in net gains from the October 2025 OpenAI PBC recapitalization — and $142,631M ($19.16 diluted EPS) on an LTM Q1 FY2027 basis.",
    )
    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 7 - Consolidated Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2031E)",
              "Microsoft FY2024 & FY2026 Form 10-K; internal Base Case draft model [ASSUMPTION].", 5.9)

    # Consolidated Income Statement Table (FY24A–FY31E)
    is_cols = ["D", "E", "F", "G", "H", "I", "J", "K", "L"]
    is_hdrs = ["Income Statement ($M, ex. EPS)", "FY24A", "FY25A", "FY26A", "LTM Q1", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Total Revenue"] + [fmt_m(float(ws_is[f"{c}6"].value)) for c in is_cols],
        ["  YoY Growth (%)"] + [fmt_pct(float(ws_is[f"{c}7"].value)) for c in is_cols],
        ["Cost of Revenue"] + [fmt_m(float(ws_is[f"{c}8"].value)) for c in is_cols],
        ["Gross Profit"] + [fmt_m(float(ws_is[f"{c}9"].value)) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_pct(float(ws_is[f"{c}10"].value)) for c in is_cols],
        ["R&D Expense"] + [fmt_m(float(ws_is[f"{c}11"].value)) for c in is_cols],
        ["Sales & Marketing"] + [fmt_m(float(ws_is[f"{c}12"].value)) for c in is_cols],
        ["General & Administrative"] + [fmt_m(float(ws_is[f"{c}13"].value)) for c in is_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(float(ws_is[f"{c}15"].value)) for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(float(ws_is[f"{c}16"].value)) for c in is_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(float(ws_is[f"{c}17"].value)) for c in is_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_pct(float(ws_is[f"{c}18"].value)) for c in is_cols],
        ["GAAP Net Income"] + [fmt_m(float(ws_is[f"{c}25"].value)) for c in is_cols],
        ["GAAP Diluted EPS ($/sh)"] + [f"${float(ws_is[f'{c}28'].value):.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.86] + [0.56] * 9,
        bold_rows=[0, 3, 8, 10, 12], total_rows=[13],
        source="Microsoft FY2026 Form 10-K, Q1 FY2027 Form 10-Q; internal MSFT_Financial_Model_2026-11-28.xlsx [ASSUMPTION].",
        font_size=7.1,
    )

    add_h2(doc, "4.2 Segment, Product & Geographic Projection Assumptions (FY2027E–FY2031E)")
    add_rich_paragraph(
        doc,
        "Our Base Case projections [ASSUMPTION] model consolidated revenue compounding at a **15.6% 5-year CAGR** from $331,839M in FY2026A to **$684,667M in FY2031E**. Growth is anchored by Server Products and Cloud Services (Azure + Server), projected to expand +38.0% in FY2027E (blending Q1 FY2027 standalone Azure +48.2% and Q2 guidance of 49%–50% CC with low-single-digit declines in on-premises server licensing) before moderating smoothly to +28.0% (FY2028E), +22.0% (FY2029E), +17.0% (FY2030E), and +13.5% (FY2031E). Microsoft 365 Commercial compounds at 15.0% in FY2027E moderating to 9.0% by FY2031E as E5/E7 upgrades and Copilot Credits offset slower 5% seat additions. Geographically, U.S. revenue share edges up from 51.5% (FY2026A) toward 53.5% (FY2031E) driven by domestic hyperscale AI datacenter demand.",
    )
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 8 - Revenue by Operating Segment (Stacked Area, FY2024A–FY2031E)",
              "Microsoft FY2026 Form 10-K (Note 21); internal Base Case model [ASSUMPTION].", 5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 9 - Revenue by Geography: United States vs. Other Countries (FY2022A–FY2031E)",
              "Microsoft FY2024 & FY2026 Form 10-K, Q1 FY2027 Form 10-Q; internal model [ASSUMPTION].", 5.9)

    # Segment & Geographic Summary Table
    seg_cols = ["D", "E", "F", "H", "I", "J", "K", "L"]
    seg_hdrs = ["Segment & Geo Revenue ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    seg_rows = [
        ["Intelligent Cloud (IC)"] + [fmt_m(float(ws_rev[f"{c}22"].value)) for c in seg_cols],
        ["Productivity & Business Proc. (PBP)"] + [fmt_m(float(ws_rev[f"{c}21"].value)) for c in seg_cols],
        ["More Personal Computing (MPC)"] + [fmt_m(float(ws_rev[f"{c}23"].value)) for c in seg_cols],
        ["Total Segment Revenue"] + [fmt_m(float(ws_rev[f"{c}24"].value)) for c in seg_cols],
        ["United States"] + [fmt_m(float(ws_rev[f"{c}29"].value)) for c in seg_cols],
        ["Other Countries (International)"] + [fmt_m(float(ws_rev[f"{c}30"].value)) for c in seg_cols],
        ["United States % Mix"] + [fmt_pct(float(ws_rev[f"{c}32"].value)) for c in seg_cols],
    ]
    add_styled_table(
        doc, seg_hdrs, seg_rows,
        col_widths=[2.10] + [0.60] * 8,
        bold_rows=[3], total_rows=[3],
        source="Microsoft FY2026 Form 10-K (Note 21); internal Revenue Model tab [ASSUMPTION]. Reconciliation check = $0 every period.",
        font_size=7.4,
    )

    add_h2(doc, "4.3 Margin Architecture, OpEx Leverage & The AI CapEx-to-FCF Cycle")
    add_rich_paragraph(
        doc,
        "The central financial tension in Microsoft's model is the divergence between near-term GAAP operating profitability and free cash flow conversion. As Microsoft deploys ~$158.5B in FY2027E and ~$158.9B in FY2028E cash CapEx (plus non-cash datacenter finance leases) predominantly into 2-to-6-year GPUs and servers, D&A rises from $38,534M (11.6% of revenue) in FY2026A to $58,196M (14.5%) in FY2027E and peaks at 16.0% of revenue in FY2029E [ASSUMPTION]. Gross margin troughs modestly at 66.4% in FY2028E before recovering to 67.5% by FY2031E as Maia custom silicon scales and high-margin Copilot/software mix rises. Simultaneously, disciplined OpEx ratios (total OpEx declining from 21.2% of revenue in FY2026A to 17.2% by FY2031E) expand GAAP EBIT margins to 50.3% and GAAP EBITDA margins to 65.3%. Crucially, as cash CapEx intensity normalizes from 39.5% (FY2027E) toward 16.5% (FY2031E), Levered Free Cash Flow inflects explosively from $67.0B (FY2026A) and $78.2B (FY2027E) to $301.0B (44.0% FCF margin) by FY2031E.",
    )
    add_chart(doc, "chart_08_gross_and_operating_margins.png",
              "Figure 10 - Gross Margin, GAAP EBITDA Margin & GAAP Operating Margin (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Base Case model [ASSUMPTION].", 5.9)
    add_chart(doc, "chart_09_opex_leverage_trajectory.png",
              "Figure 11 - Operating Expense Leverage: R&D, S&M & G&A % of Revenue (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Base Case model [ASSUMPTION].", 5.9)
    add_chart(doc, "chart_10_ai_capex_vs_da_and_fcf.png",
              "Figure 12 - AI Infrastructure Supercycle: Cash CapEx vs. D&A vs. Levered FCF (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Cash Flow Statement tab [ASSUMPTION].", 5.9)
    add_chart(doc, "chart_11_cfo_and_fcf_conversion.png",
              "Figure 13 - Operating Cash Flow, Levered FCF & Cash Conversion Recovery (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Cash Flow Statement tab [ASSUMPTION].", 5.9)

    # Cash Flow & Balance Sheet Highlights Table
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_m(float(ws_cf[f"{c}11"].value)) for c in is_cols],
        ["Depreciation & Amortization"] + [fmt_m(float(ws_cf[f"{c}7"].value)) for c in is_cols],
        ["Stock-Based Compensation"] + [fmt_m(float(ws_cf[f"{c}8"].value)) for c in is_cols],
        ["Cash CapEx (PP&E Additions)"] + [fmt_m(float(ws_cf[f"{c}16"].value)) for c in is_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(float(ws_cf[f"{c}31"].value)) for c in is_cols],
        ["  Levered FCF Margin (%)"] + [fmt_pct(float(ws_cf[f"{c}32"].value)) for c in is_cols],
        ["Share Repurchases"] + [fmt_m(float(ws_cf[f"{c}25"].value)) for c in is_cols],
        ["Cash Dividends Paid"] + [fmt_m(float(ws_cf[f"{c}26"].value)) for c in is_cols],
        ["Ending Cash & ST Investments"] + [fmt_m(float(ws_bs[f"{c}8"].value)) for c in is_cols],
        ["Gross Debt (incl. Fin. Leases)"] + [fmt_m(float(ws_bs[f"{c}42"].value)) for c in is_cols],
        ["Total Stockholders' Equity"] + [fmt_m(float(ws_bs[f"{c}40"].value)) for c in is_cols],
        ["Balance Sheet Check (= 0)"] + [f"${float(ws_bs[f'{c}44'].value):.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow & BS Highlights ($M)"] + is_hdrs[1:], cf_rows,
        col_widths=[1.86] + [0.56] * 9,
        bold_rows=[0, 4, 8, 9, 10], total_rows=[4, 11],
        source="Microsoft Form 10-K/10-Q; internal Cash Flow Statement & Balance Sheet tabs [ASSUMPTION]. Balance Check = $0.00 every period.",
        font_size=7.1,
    )

    add_chart(doc, "chart_12_capital_returns_and_balance_sheet.png",
              "Figure 14 - Shareholder Capital Returns: Dividends & Buybacks (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Cash Flow Statement tab [ASSUMPTION].", 5.9)
    add_chart(doc, "chart_13_debt_and_lease_maturity.png",
              "Figure 15 - AAA Balance Sheet Structure & Datacenter Lease Maturity Schedule (Q1 FY2027A)",
              "Microsoft Q1 FY2027 Form 10-Q (filed 2026-10-28), Balance Sheet & Note 12.", 5.9)
    add_chart(doc, "chart_19_net_income_and_eps.png",
              "Figure 16 - GAAP Net Income & Diluted EPS Compounding (FY2022A–FY2031E)",
              "Microsoft Form 10-K; internal Income Statement tab [ASSUMPTION].", 5.9)

    add_h2(doc, "4.4 Scenario Analysis (Bear / Base / Bull)")
    add_rich_paragraph(
        doc,
        "Using our single workbook Case selector (`Scenarios!C4`), we model three comprehensive operating regimes across FY2027E–FY2031E [ASSUMPTION]: **Bear Case (20% probability)** reflecting enterprise AI digestion, OpenAI multi-cloud leakage, heavier GPU depreciation (65.0% terminal gross margin), and 10.5% revenue CAGR; **Base Case (60% probability)** reflecting durable Azure/Copilot compounding (15.6% revenue CAGR, 65.3% FY31E EBITDA margin, CapEx normalizing to 16.5%); and **Bull Case (20% probability)** capturing an agentic AI supercycle, rapid E7/Copilot Credit adoption, and faster Maia custom silicon margin inflection (19.6% revenue CAGR, 67.9% FY31E EBITDA margin).",
    )
    sc_hdrs = ["Scenario Comparison Metric", "FY2026A", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    sc_rows = [
        ["FY2031E Total Revenue ($M)", fmt_m(float(ws_is["F6"].value)), fmt_m(float(ws_sc["D73"].value)), fmt_m(float(ws_sc["E73"].value)), fmt_m(float(ws_sc["F73"].value))],
        ["FY2026A–FY2031E Revenue CAGR (%)", "—", fmt_pct(float(ws_sc["D74"].value)), fmt_pct(float(ws_sc["E74"].value)), fmt_pct(float(ws_sc["F74"].value))],
        ["FY2031E GAAP EBITDA ($M)", fmt_m(float(ws_is["F17"].value)), fmt_m(float(ws_sc["D75"].value)), fmt_m(float(ws_sc["E75"].value)), fmt_m(float(ws_sc["F75"].value))],
        ["FY2031E GAAP EBITDA Margin (%)", fmt_pct(float(ws_is["F18"].value)), fmt_pct(float(ws_sc["D76"].value)), fmt_pct(float(ws_sc["E76"].value)), fmt_pct(float(ws_sc["F76"].value))],
        ["FY2031E GAAP Diluted EPS ($/sh)", f"${float(ws_is['F28'].value):.2f}", f"${float(ws_sc['D78'].value):.2f}", f"${float(ws_sc['E78'].value):.2f}", f"${float(ws_sc['F78'].value):.2f}"],
        ["FY2031E Levered Free Cash Flow ($M)", fmt_m(float(ws_cf["F31"].value)), fmt_m(float(ws_sc["D79"].value)), fmt_m(float(ws_sc["E79"].value)), fmt_m(float(ws_sc["F79"].value))],
        ["Cumulative 5Y Levered FCF (FY27–31E)", "—", fmt_m(float(ws_sc["D80"].value)), fmt_m(float(ws_sc["E80"].value)), fmt_m(float(ws_sc["F80"].value))],
        ["Terminal Growth Rate (g) / Exit Mult.", "—", "2.50% / 12.0x", "3.00% / 14.0x", "3.25% / 16.0x"],
        ["Implied DCF Share Price (Perpetuity)", f"${cur_px:.2f} (Curr.)", f"${float(ws_sc['D81'].value):.2f}", f"${float(ws_sc['E81'].value):.2f}", f"${float(ws_sc['F81'].value):.2f}"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[2.50, 1.10, 1.10, 1.10, 1.10],
        bold_rows=[0, 4, 8], total_rows=[8],
        source="Internal MSFT_Financial_Model_2026-11-28.xlsx (Scenarios tab; verified across Cases 1, 2, and 3) [ASSUMPTION].",
        font_size=8.0,
    )
    add_chart(doc, "chart_14_scenarios_revenue_and_ebitda.png",
              "Figure 17 - Bear / Base / Bull Operating Scale & Implied Intrinsic DCF Valuation",
              "Internal MSFT Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].", 5.9)

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "5. Valuation Analysis & 12-Month Price Target")

    add_h2(doc, "5.1 WACC Build & Discounted Cash Flow (DCF) Valuation")
    add_rich_paragraph(
        doc,
        f"Our intrinsic DCF valuation uses a gross-capitalization WACC of **{wacc_v*100:.2f}%** (Risk-Free Rate 4.94% per 10Y US Treasury `^TNX` on 2026-11-27, 5Y monthly Beta 1.05, US ERP 4.50% → Cost of Equity 9.67%; Pre-Tax AAA Debt Cost 5.30% × (1 - 21.0% tax rate) → After-Tax Debt Cost 4.19%; gross capital weights 97.20% Equity / 2.80% Debt across $3,698.4B diluted Market Cap and $106.5B Gross Debt incl. finance leases). Explicit annual UFCFs (FY2027E–FY2031E, retaining SBC as a real economic expense) are discounted mid-year (`t - 0.5`), Perpetuity Growth Terminal Value (`g = {g_v*100:.2f}%`) is discounted consistently at mid-year `N - 0.5 = 4.5`, and Exit-Multiple Terminal Value (`14.0x` FY2031E EBITDA) is discounted strictly at end-of-year `N = 5.0`.",
    )
    add_rich_paragraph(
        doc,
        f"**Terminal Value Concentration Disclosure ({tv_pct*100:.1f}% of EV):** Terminal value represents {tv_pct*100:.1f}% of Implied Enterprise Value ($3,469.5B), above the 50%–70% mature-company diagnostic benchmark. Rather than artificially tuning WACC or terminal growth, we retain our fundamental inputs and disclose the clear economic driver: Microsoft's historic $317B FY2027E–FY2028E cash CapEx wave temporarily depresses near-term explicit UFCF ($64B / $106B) before cash generation inflects toward $271B in FY2031E. Our Equity Bridge deducts $106.5B of Gross Debt (bonds + finance leases; excluding ASC 842 operating lease liabilities to avoid double-counting rent expensed in EBIT) and adds $64.5B of Cash & ST Investments plus $37.8B of Long-Term Equity Investments (carrying OpenAI at conservative $12.4B book value), yielding **${dcf_perp:.2f}/share (-6.3%)** on Perpetuity Growth and **${dcf_exit:.2f}/share (+24.1%)** on Exit Multiple.",
    )

    # WACC & DCF Bridge Summary Table
    dcf_hdrs = ["DCF Valuation Bridge Component ($M, except per-share)", "Perpetuity (g=3.00%)", "Exit Mult. (14.0x)", "Methodology / Source"]
    dcf_rows = [
        ["Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", fmt_m(float(ws_dcf["C54"].value)), fmt_m(float(ws_dcf["C54"].value)), "Mid-year t = 0.5..4.5 @ 9.51% WACC"],
        ["PV of Terminal Value", fmt_m(float(ws_dcf["C55"].value)), fmt_m(float(ws_dcf["C73"].value)), "Perp. t=4.5 (82.1% EV); Exit strictly t=5.0"],
        ["Implied Enterprise Value (EV)", fmt_m(float(ws_dcf["C56"].value)), fmt_m(float(ws_dcf["C74"].value)), "PV(UFCFs) + PV(Terminal Value)"],
        ["Less: Total Gross Debt (Bonds + Finance Leases)", fmt_m(float(ws_dcf["C57"].value)), fmt_m(float(ws_dcf["C57"].value)), "Q1 FY27A ($35.5B bonds + $71.0B fin. leases)"],
        ["Plus: Cash & Short-Term Marketable Securities", fmt_m(float(ws_dcf["C60"].value)), fmt_m(float(ws_dcf["C60"].value)), "Q1 FY27A ($20.3B cash + $44.2B ST inv.)"],
        ["Plus: Equity & Long-Term Investments", fmt_m(float(ws_dcf["C61"].value)), fmt_m(float(ws_dcf["C61"].value)), "Q1 FY27A book value (incl. OpenAI $12.4B)"],
        ["Implied Equity Value", fmt_m(float(ws_dcf["C62"].value)), fmt_m(float(ws_dcf["C74"].value) + float(ws_dcf["C57"].value) + float(ws_dcf["C60"].value) + float(ws_dcf["C61"].value)), "Complete bridge; zero ASC 842 double-count"],
        ["Fully Diluted Shares Outstanding (TSM, M)", f"{float(ws_dcf['C63'].value):,.1f}", f"{float(ws_dcf['C63'].value):,.1f}", "7,426.2M basic + 78.0M RSUs ($0 strike)"],
        ["Implied Intrinsic Share Price ($/sh)", f"${dcf_perp:.2f}", f"${dcf_exit:.2f}", f"vs. ${cur_px:.2f} current ({float(ws_dcf['C65'].value)*100:+.1f}% / {float(ws_dcf['C76'].value)*100:+.1f}%)"],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.55, 1.15, 1.15, 2.05],
        bold_rows=[2, 6], total_rows=[8],
        source="Internal MSFT_Financial_Model_2026-11-28.xlsx (WACC & DCF tabs; validated via recalc_xlsx.py & validate_dcf.py).",
        font_size=7.8,
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 18 - DCF Enterprise-to-Equity Valuation Bridge Waterfall ($B)",
              "Internal MSFT DCF Model & Q1 FY2027 Form 10-Q Balance Sheet.", 5.9)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - DCF Perpetuity Sensitivity 5×5 Heatmap (WACC vs. Terminal Growth g)",
              "Internal MSFT DCF Model (DCF!B79:G84). Center cell = $461.79.", 5.6)
    add_chart(doc, "chart_18_dcf_exit_multiple_heatmap.png",
              "Figure 20 - DCF Exit-Multiple Sensitivity 5×5 Heatmap (WACC vs. Year-5 Exit EV/EBITDA)",
              "Internal MSFT DCF Model (DCF!B87:G92). Center cell = $611.56.", 5.6)

    # 5.2 Comparable Companies
    add_h2(doc, "5.2 Comparable Company Analysis")
    add_rich_paragraph(
        doc,
        "We compare Microsoft against 7 large-cap US GAAP hyperscale cloud, Big Tech, and enterprise software peers (AMZN, GOOGL, AAPL, ORCL, CRM, NOW, META) using closing prices as of November 27, 2026. Microsoft trades at 14.9x FY2027E EV/EBITDA and 24.1x calendarized NTM GAAP P/E — modest premiums to peer medians (13.7x EV/EBITDA, 18.0x P/E) that are fully justified by Microsoft's #1 LTM GAAP EBITDA margin (59.3% vs. 35.8% peer median), #1 GAAP operating margin (47.1% vs. 33.0% median), AAA balance sheet, and $677B contracted backlog.",
    )
    cmp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap ($B)", "EV ($B)", "LTM Gr.", "EBITDA Mgn", "EV/NTM Rev", "EV/NTM EBITDA", "NTM P/E"]
    cmp_rows = []
    for r in list(range(6, 13)) + [14, 15, 16, 17, 18, 20]:
        nm = str(ws_cmp[f"A{r}"].value).replace(" (Target — Live Model)", " (Target)")
        tk = str(ws_cmp[f"B{r}"].value) if r not in range(14, 19) else ""
        px_s = f"${float(ws_cmp[f'C{r}'].value):.2f}" if r not in range(14, 19) else "—"
        mc_s = f"${float(ws_cmp[f'D{r}'].value):,.1f}" if r not in range(14, 19) else "—"
        ev_s = f"${float(ws_cmp[f'F{r}'].value):,.1f}" if r not in range(14, 19) else "—"
        cmp_rows.append([
            nm, tk, px_s, mc_s, ev_s,
            fmt_pct(float(ws_cmp[f"K{r}"].value)),
            fmt_pct(float(ws_cmp[f"L{r}"].value)),
            f"{float(ws_cmp[f'M{r}'].value):.1f}x",
            f"{float(ws_cmp[f'N{r}'].value):.1f}x",
            f"{float(ws_cmp[f'O{r}'].value):.1f}x",
        ])
    add_styled_table(
        doc, cmp_hdrs, cmp_rows,
        col_widths=[1.48, 0.48, 0.56, 0.72, 0.72, 0.54, 0.62, 0.60, 0.64, 0.54],
        bold_rows=[7, 8, 9, 10, 11, 12], total_rows=[9, 12],
        source="Yahoo Finance closing prices (2026-11-27); internal MSFT_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).",
        font_size=7.2,
    )

    add_chart(doc, "chart_16_comps_growth_vs_multiple.png",
              "Figure 21 - Peer Benchmarking: LTM EBITDA Margin vs. EV/NTM EBITDA Multiple",
              "Yahoo Finance closing data (2026-11-27); internal Comparable Companies tab.", 5.8)
    add_chart(doc, "chart_17_comps_multiples_comparison.png",
              "Figure 22 - Peer Valuation Multiples: EV/NTM EBITDA & NTM P/E Comparison",
              "Yahoo Finance closing data (2026-11-27); internal Comparable Companies tab.", 5.9)

    # 5.3 Valuation Reconciliation & Football Field
    add_h2(doc, "5.3 Valuation Reconciliation, Football Field & Catalysts")
    val_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            str(ws_val[f"A{r}"].value),
            f"${float(ws_val[f'B{r}'].value):.2f}",
            f"${float(ws_val[f'C{r}'].value):.2f}",
            f"${float(ws_val[f'D{r}'].value):.2f}",
            fmt_pct(float(ws_val[f"E{r}"].value), 0),
            f"${float(ws_val[f'F{r}'].value):.2f}",
            f"{float(ws_val[f'G{r}'].value)*100:+.1f}%",
        ])
    val_rows.append(["Published 12-Month Target Price (Rounded to $5)", "—", f"${tgt_px:.2f}", "—", f"Rating: {rating}", f"${tgt_px:.2f}", f"{upside*100:+.1f}%"])
    add_styled_table(
        doc, val_hdrs, val_rows,
        col_widths=[2.50, 0.72, 0.75, 0.72, 0.70, 0.78, 0.73],
        bold_rows=[5], total_rows=[5, 6],
        source="Internal MSFT_Financial_Model_2026-11-28.xlsx (Valuation Summary tab). Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.",
        font_size=7.6,
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23 - Valuation Football Field & 12-Month Price Target ($535.00, HOLD)",
              "Internal MSFT Valuation Model (Valuation Summary tab); Yahoo Finance price 2026-11-27.", 5.9)

    add_rich_paragraph(
        doc,
        "**Upcoming 12-Month Catalysts:** (1) **Q2 FY2027 Earnings (Late January 2027)** — execution against $96.0B–$97.1B revenue guidance, 49%–50% CC Azure growth, and E3/E7 sales motion recovery; (2) **FY2027 CapEx & FY2028 Trajectory (April/July 2027)** — evidence of CapEx growth moderating below revenue growth to unlock FY2029E+ FCF inflection; (3) **Maia Custom Silicon Scaling (2H FY2027)** — gross margin stabilization above 66.5%; and (4) **OpenAI Capital Markets Milestones (2027)** — potential IPO or valuation events crystallizing Microsoft's ~24% equity stake ($12.4B book vs. ~$120B+ private valuation).",
    )

    # =========================================================================
    # APPENDICES: A (EXTENDED TABLES), B (CLICKABLE SOURCES), C (DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Historical & Projected Financial Summary")
    ext_cols = ["B", "C", "D", "E", "F", "H", "I", "J", "K", "L"]
    ext_hdrs = ["10-Year Summary ($M, ex. EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    ext_rows = [
        ["Total Revenue"] + [fmt_m(float(ws_is[f"{c}6"].value)) for c in ext_cols],
        ["Gross Profit"] + [fmt_m(float(ws_is[f"{c}9"].value)) for c in ext_cols],
        ["GAAP EBIT"] + [fmt_m(float(ws_is[f"{c}15"].value)) for c in ext_cols],
        ["GAAP EBITDA"] + [fmt_m(float(ws_is[f"{c}17"].value)) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_m(float(ws_is[f"{c}25"].value)) for c in ext_cols],
        ["Diluted EPS ($)"] + [f"${float(ws_is[f'{c}28'].value):.2f}" for c in ext_cols],
        ["Operating Cash Flow"] + [fmt_m(float(ws_cf[f"{c}11"].value)) for c in ext_cols],
        ["Cash CapEx"] + [fmt_m(float(ws_cf[f"{c}16"].value)) for c in ext_cols],
        ["Levered FCF"] + [fmt_m(float(ws_cf[f"{c}31"].value)) for c in ext_cols],
        ["Total Assets"] + [fmt_m(float(ws_bs[f"{c}20"].value)) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(float(ws_bs[f"{c}36"].value)) for c in ext_cols],
        ["Total Equity"] + [fmt_m(float(ws_bs[f"{c}40"].value)) for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, ext_rows,
        col_widths=[1.50] + [0.54] * 10,
        bold_rows=[0, 2, 4, 8, 9], total_rows=[8],
        source="Microsoft FY2022–FY2026 Form 10-K filings; internal MSFT_Financial_Model_2026-11-28.xlsx [ASSUMPTION].",
        font_size=6.8,
    )

    add_h1(doc, "Appendix B: Data Sources & Primary References")
    sources_list = [
        ("Microsoft Q1 FY2027 Form 10-Q (period ended September 30, 2026, filed October 28, 2026)", "https://www.sec.gov/Archives/edgar/data/789019/000119312526436133/msft-20260930.htm"),
        ("Microsoft 2026 Definitive Proxy Statement (Form DEF 14A, filed October 21, 2026)", "https://www.sec.gov/Archives/edgar/data/789019/000119312526427849/d61756ddef14a.htm"),
        ("Microsoft FY2026 Form 10-K (fiscal year ended June 30, 2026, filed July 29, 2026)", "https://www.sec.gov/Archives/edgar/data/789019/000119312526323660/msft-20260630.htm"),
        ("Microsoft FY2025 Form 10-K (fiscal year ended June 30, 2025, filed July 30, 2025)", "https://www.sec.gov/Archives/edgar/data/789019/000095017025100235/msft-20250630.htm"),
        ("Microsoft FY2024 Form 10-K (fiscal year ended June 30, 2024, filed July 30, 2024)", "https://www.sec.gov/Archives/edgar/data/789019/000095017024087843/msft-20240630.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — Microsoft Corporation (CIK 0000789019)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000789019.json"),
        ("Microsoft FY2027 Q1 Earnings Release & Conference Call Webcast (October 28, 2026)", "https://www.microsoft.com/en-us/investor/earnings/fy-2027-q1/press-release-webcast"),
        ("Microsoft Official Blog — The Next Chapter of the Microsoft–OpenAI Partnership (October 28, 2025)", "https://blogs.microsoft.com/blog/2025/10/28/the-next-chapter-of-the-microsoft-openai-partnership/"),
        ("OpenAI Announcement — The Next Phase of the Microsoft OpenAI Partnership (April 27, 2026)", "https://openai.com/index/next-phase-of-microsoft-partnership/"),
        ("Synergy Research Group — Q3 CY2026 Cloud Infrastructure Market Share Report (October 29, 2026)", "https://www.srgresearch.com/articles/cloud-market-growth-rate-surges-to-well-over-50-per-year-q3-revenues-reach-168-billion"),
        ("Federal Trade Commission — In the Matter of Microsoft Corp. and Activision Blizzard, Inc. (Dismissed May 2025)", "https://www.ftc.gov/legal-library/browse/cases-proceedings/2210077-microsoftactivision-blizzard-matter"),
    ]
    for label, url in sources_list:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(0)
        ps.paragraph_format.space_after = Pt(2.5)
        ps.paragraph_format.left_indent = Inches(0.15)
        rb = ps.add_run("•  ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(9)
        add_hyperlink(ps, label, url)
    add_rich_paragraph(doc, "•  Market Data: Yahoo Finance (`yfinance`) closing share prices, consensus estimates, 5Y monthly beta, 10-Year US Treasury yield (`^TNX`), and EUR/USD spot rate (`EURUSD=X`) as of November 27, 2026.", space_after=6, font_size=9, left_indent=0.15)

    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial advisors.",
        "**Data Sources, GAAP Basis & Assumptions:** All historical financial figures are sourced from Microsoft Corporation's primary SEC filings (Forms 10-K, 10-Q, and DEF 14A) and verified market feeds cited in Appendix B. Forward projections represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human review. GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT, EBITDA, and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month expected return thresholds: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, space_after=4, font_size=8.8)

    # Analyst Sign-Off Block
    add_styled_table(
        doc,
        ["Sign-Off Role", "Status / Placeholder", "Date"],
        [
            ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "[DATE]"],
            ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"],
            ["Compliance / Publication Gate", "DRAFT — DO NOT DISTRIBUTE EXTERNALLY", "2026-11-28"],
        ],
        col_widths=[2.3, 3.3, 1.3],
        bold_rows=[2],
        font_size=8.3,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
