#!/usr/bin/env python3
"""
Task 5: Assemble Institutional Equity Research Initiating Coverage Report (.docx) for Walmart Inc. (NASDAQ: WMT).
Reads live cached values directly from WMT_Financial_Model_2026-11-28.xlsx (data_only=True),
incorporates Task 1 prose verbatim (converted cleanly to native Word styles — zero raw markdown),
embeds all 18 300-DPI PNG charts (<= 6.0 inches wide), includes Page 1 INITIATING COVERAGE tearsheet,
Page 2 Word TOC field, Financial & Valuation tables, and Mandatory Appendices (Model Extracts,
Data Sources with clickable hyperlinks, and Disclosures & Important Disclaimers).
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

BASE = Path("research/companies/WMT")
MODEL_PATH = BASE / "models/WMT_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE / "reports/WMT_Research_Document_2026-11-28.md"
TASK3_PATH = BASE / "reports/WMT_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/WMT_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
LIGHT_HEX = "EDF2F8"
GREY_HEX = "F5F5F5"
RED_HEX = "C00000"

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_DARK = RGBColor(0x1A, 0x1A, 0x1A)
C_MUTED = RGBColor(0x59, 0x59, 0x59)
C_RED = RGBColor(0xC0, 0x00, 0x00)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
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
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction: str):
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


def add_styled_heading(doc, text: str, level: int = 1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else (9 if level == 2 else 6))
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = C_NAVY if level <= 2 else C_DARK
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        r.bold = True
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    return p


def add_rich_paragraph(doc, text: str, font_size: float = 9.5, space_after: float = 4.5, left_indent: float = 0.0, bold_prefix: str | None = None):
    """Parse inline **bold**, *italic*, `code` cleanly without leaving raw markdown tokens."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Inches(left_indent)
    if bold_prefix:
        rp = p.add_run(bold_prefix)
        rp.font.name = "Calibri"
        rp.font.size = Pt(font_size)
        rp.bold = True
        rp.font.color.rgb = C_NAVY

    # Strip inline markdown links [label](url) -> label
    cleaned = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    cleaned = cleaned.replace("`", "")
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", cleaned)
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
        r.font.color.rgb = C_DARK
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.8):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.bold = True
    rc.font.color.rgb = C_NAVY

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
    rs.italic = True
    rs.font.color.rgb = C_MUTED


def add_data_table(doc, headers: list[str], rows: list[list[str]], title: str | None = None, source: str | None = None,
                   bold_rows: set[int] | None = None, font_size: float = 8.2):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.bold = True
        rt.font.color.rgb = C_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = C_WHITE

    bold_rows = bold_rows or set()
    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_bold = i in bold_rows
        bg = LIGHT_HEX if is_bold else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = C_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.italic = True
        rs.font.color.rgb = C_MUTED


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into level-2 sections keyed by heading title."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc, lines: list[str]):
    """Render markdown prose, ###/#### headings, bullet lists, and markdown tables cleanly into DOCX."""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_styled_heading(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("#### "):
            add_styled_heading(doc, line[5:].strip(), level=3)
            i += 1
        elif line.startswith("|"):
            # Collect full markdown table
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                bold_set = set()
                for row_str in tbl_lines[2:]:
                    raw_cells = [c.strip() for c in row_str.strip("|").split("|")]
                    if any(c.startswith("**") for c in raw_cells):
                        bold_set.add(len(body))
                    clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                    if len(clean_cells) == len(headers):
                        body.append(clean_cells)
                if body:
                    add_data_table(doc, headers, body, bold_rows=bold_set, font_size=7.8)
        elif line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            bullet_text = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            prefix = "■  " if line.startswith("- ") else f"{line.split('.')[0]}.  "
            add_rich_paragraph(doc, bullet_text, font_size=9.3, space_after=3.5, left_indent=0.18, bold_prefix=prefix)
            i += 1
        else:
            add_rich_paragraph(doc, line, font_size=9.5, space_after=4.5)
            i += 1


# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    t1_sections = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = docx.Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" text width -> 6.0" charts fit with room to spare!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Running header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Walmart Inc. (NASDAQ: WMT) — Initiating Coverage  |  November 28, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = C_MUTED

        # Running footer with dynamic PAGE / NUMPAGES fields
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = C_MUTED
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"
        fr_pg.font.size = Pt(7.5)
        fr_pg.font.color.rgb = C_MUTED
        add_field(fr_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = C_MUTED
        fr_num = fp.add_run()
        fr_num.font.name = "Calibri"
        fr_num.font.size = Pt(7.5)
        fr_num.font.color.rgb = C_MUTED
        add_field(fr_num, "NUMPAGES")

    # Helper formatting
    f_usd_m = lambda v: f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
    f_usd_b = lambda v: f"${v/1000:,.1f}B"
    f_pct = lambda v: f"{v*100:.1f}%"
    f_pct2 = lambda v: f"{v*100:.2f}%"
    f_px = lambda v: f"${v:,.2f}"
    f_mult = lambda v: f"{v:.1f}x"

    curr_px = float(ws_dcf["C8"].value)
    tgt_px = float(ws_val["C15"].value)
    px_ret = float(ws_val["C16"].value)
    div_yld = float(ws_val["C17"].value)
    tot_ret = float(ws_val["C18"].value)
    rating = str(ws_val["C19"].value)
    mcap_b = float(ws_dcf["C12"].value) / 1000.0
    ev_b = float(ws_dcf["C19"].value) / 1000.0

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, RED_HEX)
    set_cell_margins(c0, top=40, bottom=40, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = C_WHITE

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=70, bottom=70, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(2)
    r1 = p1.add_run("INITIATING COVERAGE  |  WALMART INC. (NASDAQ: WMT)")
    r1.font.name = "Calibri"
    r1.font.size = Pt(15)
    r1.bold = True
    r1.font.color.rgb = C_WHITE
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Consumer Staples / Omnichannel Retail  |  November 28, 2026  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.8)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(3)

    # Top 2-Column Layout: Left = Rating & Market Snapshot Box, Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.columns[0].width = Inches(2.55)
    top_tbl.columns[1].width = Inches(4.45)

    left_c = top_tbl.rows[0].cells[0]
    set_cell_shading(left_c, LIGHT_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    left_lines = [
        ("RATING:", f"  {rating}", True, C_RED),
        ("12M Price Target:", f"  {f_px(tgt_px)} ({px_ret*100:+.1f}%)", True, C_NAVY),
        ("Current Price (11/27/26):", f"  {f_px(curr_px)}", True, C_DARK),
        ("Expected Total Return:", f"  {tot_ret*100:+.1f}% (incl. {div_yld*100:.2f}% div)", True, C_RED),
        ("52-Week Range:", "  $98.88 – $135.16", False, C_DARK),
        ("Market Cap (Diluted):", f"  ${mcap_b:,.1f}B", False, C_DARK),
        ("Enterprise Value:", f"  ${ev_b:,.1f}B", False, C_DARK),
        ("LTM Revenue / EBIT:", f"  ${float(ws_is['F8'].value)/1000:.1f}B / ${float(ws_is['F15'].value)/1000:.1f}B", False, C_DARK),
        ("FY27E / FY28E Adj. EPS:", f"  {f_px(float(ws_is['G43'].value))} / {f_px(float(ws_is['H43'].value))}", False, C_DARK),
        ("WACC / Terminal g:", f"  {f_pct2(float(ws_wacc['C28'].value))} / {f_pct2(float(ws_dcf['C41'].value))}", False, C_DARK),
        ("Bear / Base / Bull:", f"  ${float(ws_val['F23'].value):.0f} / ${float(ws_val['F24'].value):.0f} / ${float(ws_val['F25'].value):.0f}", False, C_DARK),
        ("Analyst Review:", "  [ANALYST NAME — REVIEW REQUIRED]", False, C_MUTED),
    ]
    for idx, (k, v, is_b, col_v) in enumerate(left_lines):
        pl = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        pl.paragraph_format.space_before = Pt(0)
        pl.paragraph_format.space_after = Pt(2.0)
        rk = pl.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.3)
        rk.bold = True
        rk.font.color.rgb = C_DARK
        rv = pl.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.5 if idx <= 1 else 8.3)
        rv.bold = is_b
        rv.font.color.rgb = col_v

    right_c = top_tbl.rows[0].cells[1]
    set_cell_margins(right_c, top=20, bottom=20, left=40, right=20)
    pr = right_c.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_after = Pt(2)
    pr.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.3))
    prs = right_c.add_paragraph()
    prs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    prs.paragraph_format.space_after = Pt(0)
    rrs = prs.add_run("Figure 1: WMT 24M Stock Price vs. $108 Target (Walmart IR, Nov 27, 2026)")
    rrs.font.name = "Calibri"
    rrs.font.size = Pt(7.5)
    rrs.italic = True
    rrs.font.color.rgb = C_MUTED

    # Headline Bar
    p_hd = doc.add_paragraph()
    p_hd.paragraph_format.space_before = Pt(6)
    p_hd.paragraph_format.space_after = Pt(4)
    pShd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUB_HEX}"/>')
    p_hd._p.get_or_add_pPr().append(pShd)
    r_hd = p_hd.add_run(f"INITIATING COVERAGE — {rating} ($108 TARGET): WORLD-CLASS 5.0/5 MOAT, BUT 46x EPS VALUATION PRICES IN PERFECTION")
    r_hd.font.name = "Calibri"
    r_hd.font.size = Pt(9.5)
    r_hd.bold = True
    r_hd.font.color.rgb = C_NAVY

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        ("Initiating at SELL with a $108.00 12-Month Target (-18.9% Price / -18.1% Total Return): ",
         "We initiate coverage on Walmart Inc. (NASDAQ: WMT) with a SELL rating despite awarding the franchise our highest structural moat score (5.0/5.0). Following its Dec 2025 Nasdaq transfer and Jan 2026 Nasdaq-100 inclusion, WMT trades at $133.13—46.2x FY27E Adj. EPS ($2.88), 40.5x FY28E EPS ($3.29), and 20.3x NTM EV/EBITDA vs. a 4.94% 10Y Treasury yield. Every intrinsic and relative anchor in our model sits below spot: Perpetuity DCF ($79.14), Exit Multiple DCF ($119.55), and Quality-Adjusted Comps ($115.05–$124.34)."),
        ("Omnichannel Flywheel & High-Margin Ecosystem Are Real and Compounding: ",
         "Walmart delivered $713.2B FY26 revenue ($745.2B LTM Q3 FY27) and 15.4% LTM ROI (+60 bps YoY). Store-fulfilled pickup/delivery (>80% of U.S. digital orders) reaches 96% of U.S. households within 3 hours and 60% in <30 minutes, driving 11 straight quarters of 20%+ U.S. e-commerce growth (+23% in Q3 FY27). Global ads reached ~$6.4B in FY26 (+46%; U.S. +37% in Q3 FY27 aided by VIZIO & Vibe.co), while global membership fees grew +17% (bolstered by the Oct 2026 $120/yr Walmart+/Sam's Club Plus bundle)."),
        ("Q3 FY27 Beat-and-Raise Highlights Both Profit Leverage and Margin Sensitivities: ",
         "Q3 FY27 revenue rose 5.2% to $188.8B with GAAP OI +16.0% (+5.5% adj. cc) and Adj. EPS of $0.65, leading CEO John Furner to lift FY27E guidance to 4.9%–5.2% net sales growth (cc), 8.0%–8.6% adj. OI growth (cc), and $2.84–$2.89 adj. EPS. However, disconfirming signals warrant caution: U.S. OpEx deleveraged 45 bps on depreciation/claims, Sam's Club OI fell -15.8% on bundle allocation/LIFO, Medicare MFP created a ~70 bps U.S. comp drag, and inventory (+8.1% to $70.6B) outpaced sales."),
        ("Heavy Automation CapEx & Multiple Risk Favor Waiting for $100–$105 Entry Zone: ",
         "FY27E CapEx guidance of ~4.0% of sales ($29.8B; $30.6B LTM) compresses LTM FCF to $12.9B (1.2% FCF yield) while gross debt climbed to $64.3B after $6.5B Q3 debt issuance. Our Base Case models 4.7% FY26–31E revenue CAGR and +121 bps GAAP EBIT margin expansion to 5.39% [ASSUMPTION], yet still supports only a $108 target (prob-weighted $105.06). We await a pullback toward $100–$105 (~30x–32x NTM EPS) to turn constructive."),
    ]
    for b_hdr, b_txt in p1_bullets:
        add_rich_paragraph(doc, b_txt, font_size=8.6, space_after=3.0, left_indent=0.12, bold_prefix=f"■  {b_hdr}")

    # Page 1 Financial & Valuation Summary Table (FY24A, FY25A, FY26A, FY27E, FY28E)
    p1_cols = [3, 4, 5, 7, 8]
    p1_hdrs = ["Financial & Valuation Summary ($M, except per-share)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenues ($M)"] + [f_usd_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["   YoY Revenue Growth (%)"] + ["6.0%" if c == 3 else f_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["Gross Profit Rate (% of Net Sales)"] + [f_pct2(ws_is.cell(12, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [f_usd_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["   GAAP Operating Margin (%)"] + [f_pct2(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [f_usd_m(ws_is.cell(39, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f_px(ws_is.cell(33, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [f_px(ws_is.cell(43, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [f_usd_m(ws_cf.cell(33, c).value) for c in p1_cols],
        ["Implied P/E (at $133.13 / Adj. EPS)"] + [f_mult(curr_px / ws_is.cell(43, c).value) for c in p1_cols],
        ["Implied EV / EBITDA (at Current EV $1,115.6B)"] + [f_mult(float(ws_dcf["C19"].value) / ws_is.cell(39, c).value) for c in p1_cols],
    ]
    add_data_table(
        doc, p1_hdrs, p1_rows,
        source="Walmart FY2026 Form 10-K (filed Mar 13, 2026), Q3 FY2027 Form 8-K (Nov 19, 2026), Draft Model [ASSUMPTION]. 'A' = Actual; 'E' = Estimate.",
        bold_rows={0, 3, 7, 8}, font_size=7.8
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_styled_heading(doc, "Table of Contents", level=1)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Dynamic Table of Contents (auto-populated on LibreOffice / Microsoft Word field update):")
    r_tn.font.name = "Calibri"
    r_tn.font.size = Pt(8.5)
    r_tn.italic = True
    r_tn.font.color.rgb = C_MUTED

    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Also include a clean static navigation roadmap below the TOC field for immediate visual readability
    toc_map = [
        ["Section 1", "Investment Thesis & Key Risks", "Core Thesis Pillars, Disconfirming Evidence & 12-Factor Risk Matrix"],
        ["Section 2", "Company 101: Business, History & Management", "Company Overview, 1962–2026 Milestones, Executive Bios & Governance"],
        ["Section 3", "Products, Customers & Go-to-Market", "Segment Mix, Walmart Connect/VIZIO/Vibe.co, Walmart+ & Store-Fulfilled Speed"],
        ["Section 4", "Industry Overview, Competitive Landscape & TAM", "U.S. Grocery/Retail Structure, 7-Peer Matrix & Bottom-Up TAM Sizing"],
        ["Section 5", "Financial Analysis, Projections & Scenarios", "FY24A–FY31E 3-Statement Projections, Margin Bridge, FCF & Bear/Base/Bull Cases"],
        ["Section 6", "Valuation Analysis & Recommendation", "Gross-Debt WACC, Perpetuity & Exit Multiple DCF, 5×5 Sensitivities, Comps & Football Field"],
        ["Appendix A", "Extended Financial Model Tables", "Full Income Statement, Cash Flow Statement & Balance Sheet Extracts"],
        ["Appendix B", "Data Sources & References", "Primary SEC EDGAR Filings, Earnings Releases & Market Data (Clickable Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory Draft Notice, Non-Advice Disclaimer & Analyst Review Sign-Off"],
    ]
    add_data_table(doc, ["Section", "Report Chapter", "Key Analytical Scope"], toc_map, title="Report Structure Overview", font_size=8.3)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_styled_heading(doc, "1. Investment Thesis & Key Risks", level=1)
    add_styled_heading(doc, "1.1 Core Investment Thesis: Extraordinary Moat, Stretched Valuation", level=2)
    add_rich_paragraph(
        doc,
        "We initiate coverage on Walmart Inc. (**NASDAQ: WMT**) with a **SELL** rating and a **12-month Price Target of $108.00**, implying **-18.9% share price downside** and **-18.1% expected total return** (including the $0.99/share FY2027 annual dividend, 0.74% yield) from the November 27, 2026 closing price of **$133.13**. Our negative stock call is **not** a bearish verdict on Walmart's business quality—on the contrary, Walmart possesses one of the widest competitive moats in global public equities (5.0/5.0 structural moat), combining $745.2 billion in trailing-twelve-month revenue, ~21% U.S. grocery share, and an increasingly powerful high-margin digital profit flywheel. Rather, our SELL rating reflects strict valuation discipline: following a +26.8% 52-week rally and passive index inflows surrounding its December 9, 2025 transfer to Nasdaq and January 20, 2026 addition to the Nasdaq-100 Index, WMT trades at **46.2x FY2027E Adjusted EPS ($2.88)**, **40.5x FY2028E Adjusted EPS ($3.29)**, **20.3x NTM EV/EBITDA**, and **~81x LTM Free Cash Flow** against a **4.94% 10-year U.S. Treasury yield**."
    )
    add_rich_paragraph(
        doc,
        "Four foundational pillars underpin Walmart's structural business strength—and simultaneously explain why investors have bid the multiple to historic highs:"
    )
    thesis_pillars = [
        ("1. Store-as-Fulfillment-Node Proximity Moat: ",
         "More than 80% of Walmart U.S. e-commerce orders are fulfilled directly from its 4,611 physical U.S. stores (81% owned), reaching **96% of U.S. households in under three hours** and **60% in 30 minutes or less** (Q3 FY2027 Earnings Call, Nov 19, 2026). Walmart U.S. e-commerce grew +23% YoY in Q3 FY2027—its eleventh straight 20%+ quarter—while sub-30-minute deliveries nearly tripled YoY."),
        ("2. High-Margin Digital & Membership Profit Flywheel: ",
         "Global advertising revenue surged +46% YoY to **~$6.4 billion in FY2026** and Walmart U.S. advertising grew **+37% YoY in Q3 FY2027** (+36% ex-VIZIO and Vibe.co). Paired with global membership fee growth of **+17% YoY** (reinforced by the October 2026 launch of the **$120/year Walmart+ & Sam's Club Plus bundle**) and ~50% U.S. 3P marketplace growth, these high-margin profit pools expand our Base Case consolidated GAAP EBIT margin by **+121 bps** from **4.18% (FY2026A)** to **5.39% (FY2031E)** `[ASSUMPTION]`."),
        ("3. Multi-Year Supply-Chain Automation & ROI Inflection: ",
         "Roughly 50% of U.S. e-commerce fulfillment center volume is automated alongside an expanded multi-billion-dollar Symbotic regional distribution rollout, lifting trailing-twelve-month **ROI to 15.4%** (+60 bps YoY in Q3 FY2027) and supporting our Base Case **10.2% FY26–31E GAAP EBIT CAGR**—more than double our **4.7% revenue CAGR** `[ASSUMPTION]`."),
        ("4. Why Valuation Drives Our SELL Call (Disconfirming Evidence): ",
         "Even granting Walmart 10%+ annual EBIT compounding and CapEx moderation from 4.00% (FY27E) to 2.90% of net sales (FY31E), our Perpetuity Growth DCF (`7.39%` WACC, `3.00%` `g`) yields **$79.14/share** (-40.6%), and not a single cell in our 5×5 WACC × `g` sensitivity grid (even `6.39%` WACC and `3.50%` `g` = `$122.95`) reaches `$133.13`. Near-term execution friction—Q3 FY27 U.S. OpEx deleverage of 45 bps, Sam's Club OI falling -15.8% on bundle allocation/LIFO, Medicare MFP's ~70 bps comp drag, inventory rising +8.1% to $70.6B, and $64.3B gross debt—leaves shares vulnerable to a 15%–25% multiple reset upon any growth hiccup."),
    ]
    for ph, pt in thesis_pillars:
        add_rich_paragraph(doc, pt, font_size=9.3, space_after=4.0, left_indent=0.15, bold_prefix=ph)

    add_chart(doc, "chart_14_scenario_comparison_rev_ebit_eps.png",
              "Figure 2 — Bear / Base / Bull Scenario Implied Share Prices & Core Drivers",
              "Draft Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    add_styled_heading(doc, "1.2 Comprehensive Investment Risk Assessment", level=2)
    if "9. Risk Assessment" in t1_sections:
        render_md_lines(doc, t1_sections["9. Risk Assessment"])

    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 — OVERVIEW, HISTORY & MANAGEMENT (VERBATIM TASK 1)
    # =========================================================================
    add_styled_heading(doc, "2. Company 101: Overview, History & Governance", level=1)
    add_styled_heading(doc, "2.1 Company Overview", level=2)
    if "1. Company Overview" in t1_sections:
        render_md_lines(doc, t1_sections["1. Company Overview"])

    add_chart(doc, "chart_07_ecommerce_and_advertising_flywheel.png",
              "Figure 3 — Walmart Global e-Commerce Scale ($150.4B FY26) & Membership/Advertising Flywheel",
              "Walmart FY2026 Form 10-K Note 11, Q4 FY26 & Q3 FY27 Earnings Releases, Draft Model [ASSUMPTION].")

    add_styled_heading(doc, "2.2 Company History & Strategic Transformation", level=2)
    if "2. Company History" in t1_sections:
        render_md_lines(doc, t1_sections["2. Company History"])

    add_styled_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    if "3. Management Team & Corporate Governance" in t1_sections:
        render_md_lines(doc, t1_sections["3. Management Team & Corporate Governance"])

    doc.add_page_break()

    # =========================================================================
    # SECTION 3: PRODUCTS, CUSTOMERS & GO-TO-MARKET (VERBATIM TASK 1)
    # =========================================================================
    add_styled_heading(doc, "3. Products, Services & Go-to-Market Strategy", level=1)
    add_styled_heading(doc, "3.1 Segment & Merchandise Portfolio", level=2)
    if "4. Products & Services" in t1_sections:
        render_md_lines(doc, t1_sections["4. Products & Services"])

    add_chart(doc, "chart_05_wmt_us_merchandise_mix.png",
              "Figure 4 — Walmart U.S. Audited Net Sales by Merchandise Category (FY2024A–FY2026A)",
              "Walmart FY2026 Form 10-K Note 11 (Disaggregated Revenues), filed March 13, 2026.")
    add_chart(doc, "chart_06_international_markets_mix.png",
              "Figure 5 — Walmart International Audited Net Sales by Market (FY2024A–FY2026A)",
              "Walmart FY2026 Form 10-K Note 11 (Disaggregated Revenues), filed March 13, 2026.")

    add_styled_heading(doc, "3.2 Customers & Omnichannel Go-to-Market", level=2)
    if "5. Customers & Go-to-Market Strategy" in t1_sections:
        render_md_lines(doc, t1_sections["5. Customers & Go-to-Market Strategy"])

    doc.add_page_break()

    # =========================================================================
    # SECTION 4: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM (VERBATIM TASK 1)
    # =========================================================================
    add_styled_heading(doc, "4. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_styled_heading(doc, "4.1 Industry Overview", level=2)
    if "6. Industry Overview" in t1_sections:
        render_md_lines(doc, t1_sections["6. Industry Overview"])

    add_styled_heading(doc, "4.2 Competitive Landscape & Moat Assessment", level=2)
    if "7. Competitive Landscape" in t1_sections:
        render_md_lines(doc, t1_sections["7. Competitive Landscape"])

    add_chart(doc, "chart_16_peer_margin_vs_multiple_scatter.png",
              "Figure 6 — Retail Peer Positioning: LTM EBITDA Margin vs. NTM EV/EBITDA (Bubble = Market Cap)",
              "SEC Filings, StockAnalysis / S&P Global Market Intelligence (Nov 25–27, 2026), Comparable Companies tab.")

    add_styled_heading(doc, "4.3 Market Opportunity (TAM / SAM / SOM)", level=2)
    if "8. Market Opportunity (TAM / SAM / SOM)" in t1_sections:
        render_md_lines(doc, t1_sections["8. Market Opportunity (TAM / SAM / SOM)"])

    doc.add_page_break()

    # =========================================================================
    # SECTION 5: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL MODEL)
    # =========================================================================
    add_styled_heading(doc, "5. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_styled_heading(doc, "5.1 Historical Performance & Q3 FY2027 LTM Run-Rate", level=2)
    add_rich_paragraph(
        doc,
        "Between FY2024A and FY2026A, Walmart compounded consolidated revenues at a **4.9% CAGR** ($648.1B to $713.2B) while expanding GAAP operating income from **$27.0B (4.17% margin)** to **$29.8B (4.18% margin; Non-GAAP Adjusted OI $31.0B / 4.35%)** and lifting GAAP diluted EPS from **$1.91** to **$2.73** (+19.6% 2Y CAGR; FY2026 Form 10-K). Momentum accelerated into FY2027: across 9M FY2027 (ended October 31, 2026), consolidated revenues rose **+6.1% YoY to $554.5B**, GAAP operating income rose **+16.7% YoY to $24.6B**, and trailing-twelve-month revenue reached **$745.2B** with **LTM GAAP EBIT of $33.4B (4.48% margin)**, **LTM GAAP EBITDA of $48.9B (6.56% margin)**, and **LTM ROI of 15.4%** (+60 bps YoY; Q3 FY2027 Form 8-K, November 19, 2026)."
    )
    add_rich_paragraph(
        doc,
        "Crucially, GAAP and Non-GAAP metrics must be separated explicitly: in 9M FY2027, GAAP diluted EPS ($2.09 vs. $2.20 prior year) fell optically due to a **$5.46 billion YoY pre-tax swing in equity investment fair-value marks** ($1.27B loss in 9M FY2027 vs. $4.19B gain in 9M FY2026), whereas Non-GAAP Adjusted EPS rose **+11.0% YoY** ($2.12 vs. $1.91). Similarly, Q3 FY2027 reported GAAP operating income surged +16.0% YoY partly due to lapping a $0.7B PhonePe non-cash share-based compensation modification charge in Q3 FY2026, while underlying constant-currency adjusted operating income grew a steadier **+5.5% YoY**."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 7 — Consolidated Total Revenues ($B) & YoY Growth Trajectory (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Q3 FY2027 Form 8-K, Draft Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 8 — Consolidated Net Sales by Operating Segment (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K Note 11, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 9 — Consolidated Net Sales by Geography: U.S. vs. International (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K Note 11, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_13_segment_operating_income_mix.png",
              "Figure 10 — Segment Operating Income Contribution & Margin Momentum (FY2024A–9M FY2027A)",
              "Walmart FY2026 Form 10-K Note 11 & Q3 FY2027 Form 8-K.")

    add_styled_heading(doc, "5.2 5-Year Base Case Projection Assumptions (FY2027E–FY2031E [ASSUMPTION])", level=2)
    add_rich_paragraph(
        doc,
        "Our Base Case (`Case = 2` on `Scenarios`) anchors FY2027E directly on management's raised November 19, 2026 guidance (4.9%–5.2% constant-currency net sales growth, 8.0%–8.6% adjusted OI growth cc, $2.84–$2.89 adjusted EPS, ~4.0% CapEx/net sales) and projects steady omnichannel operating leverage through FY2031E `[ASSUMPTION]`:"
    )
    proj_bullets = [
        ("Segment Revenue Build (4.7% Consolidated 5Y CAGR to $897.8B by FY31E): ",
         "Walmart U.S. net sales compound at 3.9% CAGR (4.0% FY27E tapering to 3.6% FY31E on ~3.0%–3.5% comps + 20% e-commerce); Walmart International compounds at 6.9% CAGR (10.5% FX-aided FY27E tapering to 5.5% FY31E led by Sam's China, Walmex, and Flipkart); Sam's Club U.S. compounds at 4.9% CAGR; and high-margin Membership & Other Income compounds at 12.0% CAGR ($6.75B FY26A to $11.88B FY31E) as the $120/yr Walmart+/Sam's Club Plus bundle scales."),
        ("Gross Margin Expansion (+91 bps over 5 years, 24.21% FY26A → 25.12% FY31E): ",
         "Driven by retail media/CTV mix (Walmart Connect + VIZIO + Vibe.co), 3P Marketplace commissions/WFS, and improved general merchandise mix, partially reinvested into EDLP price gaps and Rollbacks."),
        ("OSG&A Operating Leverage & SBC Discipline (20.74% FY26A → 20.72% FY31E): ",
         "OSG&A rises slightly in FY27E (20.88%) on elevated depreciation and liability claims before leveraging 16 bps by FY31E as Symbotic/AI productivity offsets rising D&A (2.01% → 2.45% of net sales). Stock-Based Compensation (~0.50% of revenue, $3.8B–$4.5B/yr) is retained as a real GAAP operating expense in EBIT and UFCF—never added back."),
        ("Automation CapEx Cycle & Free Cash Flow Inflection ($14.9B FY26A → $38.5B FY31E): ",
         "CapEx peaks at 4.00% of net sales ($29.8B) in FY27E before moderating smoothly to 2.90% ($25.7B) by FY31E as regional DC automation reaches steady state. Combined with negative working capital discipline (DPO ~43.2 days funding DIO improving from 40.2 to 39.0 days), Levered Free Cash Flow more than doubles from $14.9B (FY26A) / $17.5B (FY27E) to $38.5B by FY31E (4.28% FCF margin)."),
    ]
    for bh, bt in proj_bullets:
        add_rich_paragraph(doc, bt, font_size=9.2, space_after=3.5, left_indent=0.15, bold_prefix=f"■  {bh}")

    add_chart(doc, "chart_08_gross_margin_and_osga_trajectory.png",
              "Figure 11 — Gross Profit Margin (% Net Sales) vs. OSG&A (% Total Revenues) (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Draft Financial Model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_09_ebit_and_ebitda_margins.png",
              "Figure 12 — GAAP EBIT, GAAP EBITDA & Margin Expansion Trajectory (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Draft Financial Model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_and_dividend_growth.png",
              "Figure 13 — Diluted EPS (GAAP & Adjusted) and Annual Dividend Growth (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Draft Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_11_cfo_capex_fcf_bridge.png",
              "Figure 14 — Operating Cash Flow, Automation CapEx Intensity & FCF Inflection (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_working_capital_and_balance_sheet.png",
              "Figure 15 — Cash Conversion Cycle (DSO/DIO/DPO) & Gross Debt vs. Cash Balance (FY2024A–FY2031E)",
              "Walmart FY2026 Form 10-K, Q3 FY27 Form 8-K, Balance Sheet tab [ASSUMPTION].")

    # Segment Revenue Model Summary Table from Excel
    rev_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    rev_hdrs = ["Segment Revenue Build ($M)"] + [ws_rev.cell(5, c).value for c in rev_cols]
    rev_rows = [
        ["Walmart U.S. Net Sales"] + [f_usd_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Walmart International Net Sales"] + [f_usd_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Sam's Club U.S. Net Sales"] + [f_usd_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Total Net Sales"] + [f_usd_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Membership & Other Income"] + [f_usd_m(ws_rev.cell(14, c).value) for c in rev_cols],
        ["TOTAL CONSOLIDATED REVENUES"] + [f_usd_m(ws_rev.cell(16, c).value) for c in rev_cols],
        ["   YoY Total Revenue Growth (%)"] + ["6.0%" if c == 3 else f_pct(ws_rev.cell(17, c).value) for c in rev_cols],
    ]
    add_data_table(doc, rev_hdrs, rev_rows, title="Table 1 — Consolidated Revenue Model by Segment (FY2024A–FY2031E)",
                   source="WMT_Financial_Model_2026-11-28.xlsx (Revenue Model tab) [ASSUMPTION].", bold_rows={3, 5}, font_size=7.4)

    add_styled_heading(doc, "5.3 Bear / Base / Bull Scenario Analysis", level=2)
    scen_hdrs = ["Scenario", "Prob.", "FY26–31E Rev CAGR", "FY31E EBIT Margin", "FY31E EPS", "Blended Target ($)", "vs. Current", "Core Narrative"]
    scen_tbl_rows = [
        ["Bear Case (Case=1)", "25%", "3.1%", "4.23%", "$3.09", "$74.08", "-44.4%", "Rollback margin squeeze, tariff drag, 15.0x exit multiple"],
        ["Base Case (Case=2)", "55%", "4.7%", "5.39%", "$4.48", "$107.71", "-19.1%", "Steady omnichannel/ad leverage, 18.5x exit multiple"],
        ["Bull Case (Case=3)", "20%", "5.8%", "6.38%", "$5.76", "$136.52", "+2.5%", "Ads >$18B, rapid automation, 21.5x sustained multiple"],
        ["Prob-Weighted EV", "100%", "—", "—", "—", "$105.06", "-21.1%", "Closely corroborates $108.00 blended 12M Price Target"],
    ]
    add_data_table(doc, scen_hdrs, scen_tbl_rows, title="Table 2 — Bear / Base / Bull Scenario Summary & Probability-Weighted Valuation",
                   source="WMT_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].", bold_rows={1, 3}, font_size=7.8)

    doc.add_page_break()

    # =========================================================================
    # SECTION 6: VALUATION ANALYSIS & RECOMMENDATION (FROM EXCEL + TASK 3)
    # =========================================================================
    add_styled_heading(doc, "6. Valuation Analysis & Investment Recommendation", level=1)

    add_styled_heading(doc, "6.1 Gross-Capitalization WACC Build (7.39%)", level=2)
    add_rich_paragraph(
        doc,
        "Following institutional gross-capitalization (`E + D + P`) methodology, we derive a consolidated WACC of **7.39%** (`DCF_WACC`). Cost of Equity (`7.59%`) combines the **4.94%** 10-year U.S. Treasury yield (November 27, 2026), Walmart's **0.53** 5-year monthly beta (S&P Global Market Intelligence), and a **5.00%** U.S. equity risk premium `[ASSUMPTION]`. After-tax Cost of Debt (`4.10%`) reflects a **5.40%** pre-tax marginal borrowing cost (10Y UST + 46 bps AA/Aa2/AA corporate spread) tax-effected at Walmart's **24.0%** guidance tax rate. Gross capitalization weights (`94.29%` equity / `5.71%` gross debt / `0.00%` preferred) exclude ASC 842 operating lease obligations (rent already expensed in EBIT/UFCF) and Noncontrolling Interest (deducted directly in the equity bridge)."
    )

    wacc_tbl = [
        ["Risk-Free Rate (10Y U.S. Treasury, 2026-11-27)", f_pct2(ws_wacc["C6"].value), "YCharts / Morningstar (Nov 27, 2026)"],
        ["Equity Beta (5Y Monthly vs. S&P 500)", f"{ws_wacc['C7'].value:.2f}", "S&P Global Market Intelligence (Nov 27, 2026)"],
        ["Equity Risk Premium (ERP)", f_pct2(ws_wacc["C8"].value), "Institutional U.S. implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke)", f_pct2(ws_wacc["C10"].value), "CAPM: 4.94% + 0.53 × 5.00%"],
        ["Pre-Tax / After-Tax Cost of Debt (Kd, 24.0% tax)", f"{f_pct2(ws_wacc['C13'].value)} / {f_pct2(ws_wacc['C15'].value)}", "10Y UST + 46 bps AA/Aa2/AA credit spread"],
        ["Gross Capital Weights (Equity / Gross Debt / Pref.)", f"{f_pct2(ws_wacc['C23'].value)} / {f_pct2(ws_wacc['C24'].value)} / 0.00%", "Market Cap $1,061.5B + Gross Debt $64.3B"],
        ["Weighted Average Cost of Capital (WACC)", f_pct2(ws_wacc["C28"].value), "Named Range DCF_WACC (linked live to DCF!C18)"],
    ]
    add_data_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_tbl,
                   title="Table 3 — Weighted Average Cost of Capital (WACC) Build",
                   source="WMT_Financial_Model_2026-11-28.xlsx (WACC tab).", bold_rows={3, 6}, font_size=8.2)

    add_styled_heading(doc, "6.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    add_rich_paragraph(
        doc,
        "Explicit annual Unlevered Free Cash Flows (`FY2027E–FY2031E`, linked live from the 3-statement model, growing from **$13.6B** to **$34.4B**) are discounted using the **mid-year convention (`t - 0.5`)**, yielding **$99.3B** in explicit present value. Our primary **Perpetuity Growth Terminal Value (`g = 3.00%`, strictly `< WACC` and `<= 3.5%`)** is discounted consistently at **mid-year (`N - 0.5 = 4.5`)**, producing a PV of Terminal Value of **$585.7B** (`85.5%` of EV) and an **Implied Share Price of $79.14** (-40.6% vs. current). Our **Exit Multiple cross-check (`18.5x` FY2031E EBITDA of `$70.1B`)** is discounted strictly at **end-of-year (`N = 5.0`)**, yielding **$119.55/share** (-10.2%)."
    )
    add_rich_paragraph(
        doc,
        "*TV % of EV Diagnostic Disclosure:* Because Walmart is currently in the peak years of a ~$30B/year supply-chain automation CapEx cycle (suppressing FY27E–FY29E explicit UFCFs) alongside a defensive 7.39% WACC, Perpetuity Terminal Value represents **85.5% of Implied EV**—exceeding the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. We retain fundamental assumptions without artificial tuning and cross-check extensively via our Exit Multiple DCF ($119.55) and public trading comparables."
    )

    dcf_bridge_rows = [
        ["Terminal Assumption", "g = 3.00%", "18.5x FY31E EBITDA"],
        ["PV of 5Y Explicit UFCFs (Mid-Year t - 0.5)", f_usd_m(ws_dcf["C42"].value), f_usd_m(ws_dcf["D42"].value)],
        ["Undiscounted Terminal Value", f_usd_m(ws_dcf["C43"].value), f_usd_m(ws_dcf["D43"].value)],
        ["Terminal Value Discount Factor", f"{ws_dcf['C44'].value:.4f} (t=4.5)", f"{ws_dcf['D44'].value:.4f} (t=5.0)"],
        ["PV of Terminal Value", f_usd_m(ws_dcf["C45"].value), f_usd_m(ws_dcf["D45"].value)],
        ["Implied Enterprise Value (EV)", f_usd_m(ws_dcf["C46"].value), f_usd_m(ws_dcf["D46"].value)],
        ["   PV of Terminal Value % of EV (Diagnostic)", f_pct(ws_dcf["C47"].value), f_pct(ws_dcf["D47"].value)],
        ["Less: Total Gross Debt (Excl. Operating Leases)", f_usd_m(-ws_dcf["C13"].value), f_usd_m(-ws_dcf["C13"].value)],
        ["Less: Noncontrolling Interest (Redeemable + Nonred.)", f_usd_m(-ws_dcf["C15"].value), f_usd_m(-ws_dcf["C15"].value)],
        ["Plus: Cash ($13.4B) & Equity Investments ($3.3B)", f_usd_m(ws_dcf["C16"].value + ws_dcf["C17"].value), f_usd_m(ws_dcf["C16"].value + ws_dcf["C17"].value)],
        ["Implied Equity Value", f_usd_m(ws_dcf["C53"].value), f_usd_m(ws_dcf["D53"].value)],
        ["Fully Diluted Shares (7,920M Basic + 53.2M RSUs/PSUs)", f"{ws_dcf['C11'].value:,.1f}M", f"{ws_dcf['C11'].value:,.1f}M"],
        ["IMPLIED SHARE PRICE ($)", f_px(ws_dcf["C55"].value), f_px(ws_dcf["D55"].value)],
        ["Upside / (Downside) vs. Current ($133.13)", f_pct(ws_dcf["C56"].value), f_pct(ws_dcf["D56"].value)],
    ]
    add_data_table(doc, ["DCF Valuation Bridge ($M except per-share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)"],
                   dcf_bridge_rows, title="Table 4 — DCF Enterprise-to-Equity Valuation Bridge",
                   source="WMT_Financial_Model_2026-11-28.xlsx (DCF tab) [ASSUMPTION].", bold_rows={5, 10, 12}, font_size=8.2)

    add_chart(doc, "chart_29_dcf_ev_to_equity_bridge.png",
              "Figure 16 — Perpetuity Growth DCF Enterprise-to-Equity Value Waterfall Bridge",
              "WMT_Financial_Model_2026-11-28.xlsx (DCF tab & Q3 FY27 Balance Sheet) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 — Two-Way DCF Sensitivity Heatmaps: Perpetuity (WACC × g) & Exit Multiple (WACC × EV/EBITDA)",
              "WMT_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT grids) [ASSUMPTION].")

    add_styled_heading(doc, "6.3 Comparable Company Analysis (Public Trading Comps)", level=2)
    add_rich_paragraph(
        doc,
        "Benchmarking Walmart against six primary U.S. retail, omnichannel, club, and grocery peers (**AMZN, COST, TGT, KR, BJ, DG**) underscores WMT's valuation stretch: Walmart trades at **20.3x NTM EV/EBITDA** (+57% above the **12.9x** peer median and +45% above the **14.0x** 75th percentile) and **40.5x NTM P/E** (+111% above the **19.2x** peer median), trailing only Costco (`30.7x` EV/EBITDA / `48.2x` P/E). While Walmart deserves a structural quality premium over Target (`9.9x`), Kroger (`7.8x`), and Dollar General (`12.0x`), we assign a **quality-adjusted fair multiple of `19.0x` NTM EV/EBITDA ($124.34/sh) and `35.0x` NTM P/E ($115.05/sh)**—below Costco due to Walmart's lower ROIC (15.3% vs. 35.8%) and heavier automation CapEx burden."
    )

    comp_hdrs = ["Company (Ticker)", "Price ($)", "Mkt Cap ($B)", "EV ($B)", "LTM EBITDA %", "NTM EV/EBITDA", "NTM P/E"]
    comp_tbl_rows = []
    for r in [6, 7, 8, 9, 10, 11, 13, 14, 15, 16, 17, 19]:
        nm = str(ws_comps.cell(r, 2).value)
        px_v = ws_comps.cell(r, 3).value
        comp_tbl_rows.append([
            nm,
            f_px(px_v) if isinstance(px_v, (int, float)) else "—",
            f_usd_b(ws_comps.cell(r, 5).value),
            f_usd_b(ws_comps.cell(r, 8).value),
            f_pct(ws_comps.cell(r, 11).value),
            f_mult(ws_comps.cell(r, 15).value),
            f_mult(ws_comps.cell(r, 16).value),
        ])
    add_data_table(doc, comp_hdrs, comp_tbl_rows, title="Table 5 — Public Comparable Companies & Quartile Statistics (Nov 25–27, 2026)",
                   source="SEC Filings, StockAnalysis / S&P Global Market Intelligence, WMT_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).",
                   bold_rows={8, 11}, font_size=8.0)

    add_chart(doc, "chart_15_peer_ntm_multiples_bar.png",
              "Figure 18 — Public Peer NTM EV/EBITDA and NTM P/E Comparison",
              "SEC Filings, S&P Global Market Intelligence (Nov 25–27, 2026), Comparable Companies tab.")

    add_styled_heading(doc, "6.4 Valuation Reconciliation, Football Field & Price Target ($108.00 — SELL)", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Base vs. Current"]
    val_tbl_rows = []
    for r in [6, 7, 8, 9, 10, 11]:
        val_tbl_rows.append([
            str(ws_val.cell(r, 2).value),
            f_px(ws_val.cell(r, 3).value),
            f_px(ws_val.cell(r, 4).value),
            f_px(ws_val.cell(r, 5).value),
            f_pct(ws_val.cell(r, 6).value),
            f_px(ws_val.cell(r, 7).value),
            f_pct(ws_val.cell(r, 8).value),
        ])
    add_data_table(doc, val_hdrs, val_tbl_rows, title="Table 6 — Blended 12-Month Target Price Reconciliation (Rounded Target: $108.00)",
                   source="WMT_Financial_Model_2026-11-28.xlsx (Valuation Summary tab) [ASSUMPTION].", bold_rows={5}, font_size=8.0)

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 — Walmart Inc. (NASDAQ: WMT) Valuation Football Field ($/Share)",
              "WMT_Financial_Model_2026-11-28.xlsx (Valuation Summary tab), Walmart IR (Nov 27, 2026) [ASSUMPTION].")

    add_rich_paragraph(
        doc,
        "**Catalysts & Upside Risks to Our SELL Rating:** Key upcoming catalysts include **Q4 FY2027 earnings & initial FY2028 guidance (expected February 18, 2027)**, Walmart Connect + VIZIO + Vibe.co advertising momentum, evidence of CapEx moderation below 3.7% of net sales in FY2028, and any PhonePe IPO announcement in India. Primary upside risks to our SELL rating include a sharp decline in 10-year Treasury yields below 4.0% (lifting Perpetuity DCF above $105) or sustained Costco-like 45x+ P/E multiple persistence alongside >12% EPS compounding."
    )

    doc.add_page_break()

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    add_styled_heading(doc, "Appendix A: Extended Financial Model Extracts (FY2024A–FY2031E)", level=1)

    # Full Income Statement Extract
    is_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(5, c).value for c in rev_cols]
    is_extract_spec = [
        (6, "Net Sales", f_usd_m),
        (7, "Membership & Other Income", f_usd_m),
        (8, "Total Revenues", f_usd_m),
        (10, "Cost of Sales", f_usd_m),
        (11, "Gross Profit (Net Sales - COGS)", f_usd_m),
        (13, "OSG&A Expenses", f_usd_m),
        (15, "GAAP Operating Income (EBIT)", f_usd_m),
        (21, "Interest, Net", f_usd_m),
        (22, "Other (Gains) and Losses", f_usd_m),
        (23, "Pre-Tax Income (EBT)", f_usd_m),
        (24, "Provision for Income Taxes", f_usd_m),
        (28, "Net Income Attributable to Walmart", f_usd_m),
        (31, "Diluted Shares (M)", lambda v: f"{v:,.0f}"),
        (33, "GAAP Diluted EPS ($)", f_px),
        (39, "GAAP EBITDA ($M)", f_usd_m),
        (43, "Non-GAAP Adjusted EPS ($)", f_px),
    ]
    is_extract_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in rev_cols] for r, lbl, fn in is_extract_spec]
    add_data_table(doc, is_hdrs, is_extract_rows, title="Table A-1 — Consolidated Statements of Income (FY2024A–FY2031E)",
                   source="WMT_Financial_Model_2026-11-28.xlsx (Income Statement tab).", bold_rows={2, 6, 11, 13, 15}, font_size=7.0)

    # Cash Flow & Balance Sheet Key Lines Extract
    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [ws_cf.cell(5, c).value for c in rev_cols]
    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [f_usd_m(ws_cf.cell(13, c).value) for c in rev_cols],
        ["Capital Expenditures (CapEx)"] + [f_usd_m(ws_cf.cell(16, c).value) for c in rev_cols],
        ["Levered Free Cash Flow (FCF)"] + [f_usd_m(ws_cf.cell(33, c).value) for c in rev_cols],
        ["Dividends Paid to WMT Shareholders"] + [f_usd_m(ws_cf.cell(23, c).value) for c in rev_cols],
        ["Share Repurchases"] + [f_usd_m(ws_cf.cell(24, c).value) for c in rev_cols],
        ["Cash & Cash Equivalents (BS)"] + [f_usd_m(ws_bs.cell(6, c).value) for c in rev_cols],
        ["Inventories (BS)"] + [f_usd_m(ws_bs.cell(8, c).value) for c in rev_cols],
        ["Property & Equipment, Net (BS)"] + [f_usd_m(ws_bs.cell(11, c).value) for c in rev_cols],
        ["Total Assets (BS)"] + [f_usd_m(ws_bs.cell(16, c).value) for c in rev_cols],
        ["Total Gross Debt (ex-Op Leases)"] + [f_usd_m(ws_bs.cell(45, c).value) for c in rev_cols],
        ["Total Shareholders' Equity (BS)"] + [f_usd_m(ws_bs.cell(39, c).value) for c in rev_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(41, c).value:.2f}" for c in rev_cols],
    ]
    add_data_table(doc, cf_hdrs, cf_bs_rows, title="Table A-2 — Cash Flow & Balance Sheet Summary (Balance Check = 0.00 All Periods)",
                   source="WMT_Financial_Model_2026-11-28.xlsx (Cash Flow Statement & Balance Sheet tabs).", bold_rows={0, 2, 8, 9, 11}, font_size=7.0)

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_styled_heading(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("Walmart Inc. FY2026 Form 10-K (Ended Jan 31, 2026; filed March 13, 2026)", "https://www.sec.gov/Archives/edgar/data/104169/000010416926000055/wmt-20260131.htm"),
        ("Walmart Inc. Q3 FY2027 Form 8-K Earnings Release (Ended Oct 31, 2026; filed November 19, 2026)", "https://www.sec.gov/Archives/edgar/data/104169/000010416926000168/earningsreleasefy27q3.htm"),
        ("Walmart Inc. Q2 FY2027 Form 10-Q (Ended July 31, 2026; filed August 28, 2026)", "https://www.sec.gov/Archives/edgar/data/104169/000010416926000154/wmt-20260731.htm"),
        ("Walmart Inc. 2026 Definitive Proxy Statement — DEF 14A (filed April 23, 2026)", "https://www.sec.gov/Archives/edgar/data/104169/000119312526173673/wmt-20260423.htm"),
        ("Walmart Inc. Form 8-K: Executive Leadership Transition (filed January 16, 2026)", "https://www.sec.gov/Archives/edgar/data/104169/000010416926000023/pressrelease-11626.htm"),
        ("Walmart Inc. Form 8-K: Transfer of Exchange Listing to Nasdaq (filed November 20, 2025)", "https://www.sec.gov/Archives/edgar/data/104169/000010416925000177/wmt-20251119.htm"),
        ("Nasdaq Press Release: Walmart Inc. Joins Nasdaq-100 Index (January 9, 2026)", "https://ir.nasdaq.com/news-releases/news-release-details/walmart-inc-join-nasdaq-100-indexr-beginning-january-20th-2026"),
        ("Walmart Corporate News: Completion of Vibe.co Acquisition (August 4, 2026)", "https://corporate.walmart.com/news/2026/08/04/walmart-completes-acquisition-of-vibe-co"),
        ("Walmart Q3 FY2027 Earnings Call Transcript (November 19, 2026)", "https://fortune.com/company/walmart/earnings/q3-2027/"),
        ("Walmart Investor Relations — Historical Share Price Data (through November 27, 2026)", "https://stock.walmart.com/stock-data/historical-data"),
        ("StockAnalysis / S&P Global Market Intelligence — WMT & Peer Valuation Statistics (Nov 25–27, 2026)", "https://stockanalysis.com/stocks/wmt/statistics/"),
        ("YCharts — 10-Year U.S. Treasury Constant Maturity Yield (4.94% on November 27, 2026)", "https://ycharts.com/indicators/10_year_treasury_rate"),
        ("Fitch Ratings — Walmart Inc. Long-Term Senior Unsecured Rating (AA Affirmed Oct 2, 2026)", "https://www.fitchratings.com/entity/walmart-inc-80090564"),
    ]
    for idx, (label, url) in enumerate(sources_list, 1):
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(0)
        ps.paragraph_format.space_after = Pt(2.5)
        ps.paragraph_format.left_indent = Inches(0.18)
        rn = ps.add_run(f"{idx}.  ")
        rn.font.name = "Calibri"
        rn.font.size = Pt(8.8)
        rn.bold = True
        add_hyperlink(ps, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_styled_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        ("Draft Status Notice: ",
         "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated analytical assistance and has not been reviewed, verified, or approved by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading or portfolio execution."),
        ("Not Investment Advice: ",
         "This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial advisors before making investment decisions."),
        ("Methodology, Assumptions & Source Integrity: ",
         "Historical financial figures are extracted from primary SEC EDGAR filings (FY2026 Form 10-K, Q2 FY2027 Form 10-Q, Q3 FY2027 Form 8-K, 2026 DEF 14A) and cited market data feeds as of November 25–27, 2026. Forward-looking projections, market-sizing estimates, WACC parameters, and valuation weights tagged [ASSUMPTION] represent illustrative draft analyst estimates subject to revision. GAAP and Non-GAAP metrics are explicitly separated and reconciled."),
        ("Standardized Rating Definitions: ",
         "Buy: 12-month expected total return >= +15.0%; Hold: -10.0% to +15.0%; Sell: <= -10.0%."),
    ]
    for dh, dt in disclosures:
        add_rich_paragraph(doc, dt, font_size=8.6, space_after=4.0, bold_prefix=dh)

    # Sign-Off Table
    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY ANALYST — REVIEW REQUIRED]", "Status: PENDING"],
        ["Draft Preparation Date", "November 28, 2026", "Version: DRAFT 1.0 (Internal Only)"],
    ]
    add_data_table(doc, ["Review Gate", "Reviewer / Date", "Approval Status"], sign_rows, title="Internal Review & Sign-Off Block", font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
