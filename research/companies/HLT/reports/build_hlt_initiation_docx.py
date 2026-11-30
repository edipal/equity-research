#!/usr/bin/env python3
"""
Hilton Worldwide Holdings Inc. (HLT) — Task 5 Initiating Coverage Report Assembly (.docx)
Builds research/companies/HLT/reports/HLT_Initiation_Report_2026-11-28.docx programmatically via python-docx:
  - Reads cached values directly from LibreOffice-recalculated HLT_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Embeds all 18 300-DPI PNG charts (<= 6.0" width) with sequential Figure numbers & dated sources
  - Integrates Task 1 Company 101 prose verbatim (converted cleanly to native Word styles — zero raw markdown!)
  - Includes Page 1 INITIATING COVERAGE tearsheet, Page 2 Word TOC field, Investment Thesis & Risks,
    Company 101, Financial Analysis & Scenarios, Valuation Analysis, Appendix A (Extended Model Tables),
    Appendix B (Data Sources & References with clickable hyperlinks), and Appendix C (Mandatory Disclosures).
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

# Paths
BASE_DIR = Path("research/companies/HLT")
MODEL_PATH = BASE_DIR / "models" / "HLT_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = BASE_DIR / "reports" / "HLT_Research_Document_2026-11-28.md"
VALUATION_MD = BASE_DIR / "reports" / "HLT_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "HLT_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_SUB = "D9E1F2"
HEX_TOT = "BDD7EE"
HEX_ALT = "F5F7FA"
HEX_WARN = "FFF2CC"
HEX_BORDER = "BFBFBF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def add_hyperlink(paragraph, text: str, url: str):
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
    rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str):
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_formatted_runs(p, text, font_size=9.5, default_color=RGB_DARK):
    """Convert inline markdown **bold**, *italic*, and `code` cleanly into native Word runs."""
    # Remove backticks cleanly
    text = text.replace("`", "")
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
        r.font.color.rgb = default_color


def add_heading_bar(doc, title, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(13.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.bold = True; r.font.color.rgb = RGB_NAVY
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = RGB_DARK
    return p


def add_para(doc, text, space_after=4, font_size=9.5, italic=False, bold=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if italic or bold:
        r = p.add_run(text.replace("`", "").replace("**", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size)
        r.italic = italic; r.bold = bold; r.font.color.rgb = color
    else:
        add_formatted_runs(p, text, font_size=font_size, default_color=color)
    return p


def add_bullet(doc, text, bullet_char="• ", font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"; rb.font.size = Pt(font_size); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers, rows, right_align_from=1, highlight_rows=None, font_size=8.0, col_widths=None, title=None, source=None):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6); pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.bold = True; rt.font.color.rgb = RGB_NAVY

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
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(str(h))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGB_WHITE

    highlight_rows = set(highlight_rows or [])
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = HEX_TOT if is_hl else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"; r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2); ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = RGB_GRAY
    return tbl


def add_chart(doc, filename, caption, source, width_inches=6.0):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(6); pc.paragraph_format.space_after = Pt(2)
    pc.paragraph_format.keep_with_next = True
    rc = pc.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = RGB_NAVY

    pi = doc.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.paragraph_format.space_before = Pt(0); pi.paragraph_format.space_after = Pt(1)
    pi.paragraph_format.keep_with_next = True
    pi.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(1); ps.paragraph_format.space_after = Pt(6)
    rs = ps.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = RGB_GRAY


def fmt_m(v):
    if v is None or isinstance(v, str):
        return "-"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def fmt_eps(v):
    if v is None or isinstance(v, str):
        return "-"
    return f"${v:,.2f}" if v >= 0 else f"(${abs(v):,.2f})"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return "-"
    return f"{v*100:.1f}%"


def fmt_mult(v):
    if v is None or isinstance(v, str):
        return "-"
    return f"{v:.1f}x"


def parse_research_sections(md_path):
    """Parse Task 1 markdown into ordered dict of section_title -> lines."""
    text = md_path.read_text(encoding="utf-8")
    sections = {}
    curr = None
    for line in text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        elif curr is not None:
            sections[curr].append(line)
    return sections


def render_md_lines(doc, lines):
    """Render markdown paragraphs, subheadings, bullets, and tables cleanly into python-docx."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_heading_bar(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("#### "):
            add_heading_bar(doc, line[5:].strip(), level=3)
            i += 1
        elif line.startswith("|") and i + 1 < len(lines) and "|---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Check if next line is italicized source line
            src = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, trows, right_align_from=2 if len(hdrs) > 4 else 1,
                             highlight_rows=[len(trows) - 1] if "Total" in trows[-1][0] else [],
                             font_size=7.4 if len(hdrs) >= 7 else 8.0, source=src)
        elif line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            bullet_txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, bullet_txt, bullet_char="• ")
            i += 1
        elif line.startswith("*Source:") or line.startswith("*("):
            add_para(doc, line.strip("*"), font_size=8.5, italic=True, color=RGB_GRAY)
            i += 1
        else:
            add_para(doc, line)
            i += 1


def build_docx():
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

    doc = Document()
    # Page setup: Letter, 0.75" left/right margins (7.0" usable width; charts <= 6.0" sit comfortably centered!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Hilton Worldwide Holdings Inc. (Nasdaq: HLT) | November 28, 2026")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.italic = True; rh.font.color.rgb = RGB_GRAY

        # Running Footer with Draft Notice + PAGE of NUMPAGES
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(7.5); rf1.font.color.rgb = RGB_GRAY
        rf_pg = ftr.add_run(); rf_pg.font.name = "Calibri"; rf_pg.font.size = Pt(7.5); rf_pg.font.color.rgb = RGB_GRAY
        add_field(rf_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(7.5); rf2.font.color.rgb = RGB_GRAY
        rf_num = ftr.add_run(); rf_num.font.name = "Calibri"; rf_num.font.size = Pt(7.5); rf_num.font.color.rgb = RGB_GRAY
        add_field(rf_num, "NUMPAGES")

    # Set Normal style to Calibri 9.5pt
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # Key extracted metrics from recalculated workbook
    curr_px = float(ws_val["B5"].value)
    tgt_px = float(ws_val["B7"].value)
    imp_ret = float(ws_val["B8"].value)
    tot_ret = float(ws_val["B10"].value)
    rating = str(ws_val["B11"].value)
    mcap_b = float(ws_wacc["B20"].value) / 1000.0
    ev_b = float(ws_comp["F27"].value) / 1000.0
    wacc_pct = float(ws_wacc["B30"].value) * 100.0

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Draft Warning Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(4)
    pPr = p_draft._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_WARN}"/>'))
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(9.0); rd.font.bold = True; rd.font.color.rgb = RGB_RED

    # Main Navy Header Banner
    tbl_hdr = doc.add_table(rows=1, cols=2)
    tbl_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_hdr.autofit = False
    c_l, c_r = tbl_hdr.rows[0].cells
    c_l.width = Inches(4.8); c_r.width = Inches(2.2)
    set_cell_shading(c_l, HEX_NAVY); set_cell_shading(c_r, HEX_NAVY)
    set_cell_margins(c_l, top=70, bottom=70, left=100, right=60)
    set_cell_margins(c_r, top=70, bottom=70, left=60, right=100)
    pl = c_l.paragraphs[0]; pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE\n"); r1.font.name = "Calibri"; r1.font.size = Pt(9.5); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Hilton Worldwide Holdings Inc. (Nasdaq: HLT)"); r2.font.name = "Calibri"; r2.font.size = Pt(14.5); r2.font.bold = True; r2.font.color.rgb = RGB_WHITE
    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {rating}\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run(f"Target: ${tgt_px:.0f} ({imp_ret*100:+.1f}%) | Nov 28, 2026"); rr2.font.name = "Calibri"; rr2.font.size = Pt(8.5); rr2.font.color.rgb = RGB_WHITE

    # Two-Column Tearsheet Top Block: Left = Rating & Analyst Box, Right = Figure 1 Stock Chart
    tbl_top = doc.add_table(rows=1, cols=2)
    tbl_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_top.autofit = False
    tl, tr = tbl_top.rows[0].cells
    tl.width = Inches(2.65); tr.width = Inches(4.35)
    set_cell_shading(tl, HEX_ALT)
    set_cell_margins(tl, top=60, bottom=60, left=80, right=80)
    set_cell_margins(tr, top=30, bottom=30, left=60, right=20)

    box_lines = [
        ("Rating:", f"{rating} (Standardized Scale)"),
        ("Price (Nov 27, 2026):", f"${curr_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} ({imp_ret*100:+.1f}%)"),
        ("12M Total Return:", f"{tot_ret*100:+.1f}% (incl. 0.16% div)"),
        ("52-Week Range:", "$267.19 – $381.34"),
        ("Diluted Market Cap:", f"${mcap_b:.1f}B (224.5M shs)"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("Net Debt / TTM EBITDA:", "3.2x ($12.7B Net Debt)"),
        ("Exchange / Sector:", "Nasdaq* / Lodging"),
        ("Review Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Date:", "DRAFT | Nov 28, 2026"),
    ]
    ptl = tl.paragraphs[0]; ptl.paragraph_format.space_after = Pt(1.5); ptl.paragraph_format.line_spacing = 1.08
    for idx, (k, v) in enumerate(box_lines):
        if idx > 0:
            ptl.add_run("\n")
        rk = ptl.add_run(f"{k} "); rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.bold = True; rk.font.color.rgb = RGB_NAVY
        rv = ptl.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.bold = (idx in (0, 2)); rv.font.color.rgb = RGB_DARK
    p_fn = tl.add_paragraph(); p_fn.paragraph_format.space_before = Pt(3); p_fn.paragraph_format.space_after = Pt(0)
    rfn = p_fn.add_run("*Listing transferred from NYSE to Nasdaq effective Nov 5, 2026 (Q3'26 8-K).")
    rfn.font.name = "Calibri"; rfn.font.size = Pt(6.8); rfn.italic = True; rfn.font.color.rgb = RGB_GRAY

    ptr = tr.paragraphs[0]; ptr.alignment = WD_ALIGN_PARAGRAPH.CENTER; ptr.paragraph_format.space_after = Pt(1)
    rcap1 = ptr.add_run("Figure 1 - Hilton (HLT) 24-Month Stock Performance vs. S&P 500\n")
    rcap1.font.name = "Calibri"; rcap1.font.size = Pt(8.2); rcap1.font.bold = True; rcap1.font.color.rgb = RGB_NAVY
    ptr.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.15))
    psrc1 = tr.add_paragraph(); psrc1.alignment = WD_ALIGN_PARAGRAPH.CENTER; psrc1.paragraph_format.space_after = Pt(0)
    rsrc1 = psrc1.add_run("Source: Yahoo Finance daily closing prices through Nov 27, 2026.")
    rsrc1.font.name = "Calibri"; rsrc1.font.size = Pt(7.0); rsrc1.italic = True; rsrc1.font.color.rgb = RGB_GRAY

    # Headline Bar
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(5); p_hl.paragraph_format.space_after = Pt(3)
    p_hl._p.get_or_add_pPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_SUB}"/>'))
    rhl = p_hl.add_run("INITIATING AT HOLD ($341 TARGET) | PREMIER ASSET-LIGHT ROYALTY COMPOUNDER PRICED FOR PERFECTION")
    rhl.font.name = "Calibri"; rhl.font.size = Pt(9.5); rhl.font.bold = True; rhl.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating coverage at HOLD with a $341 12-month target (-7.8% vs. $369.94):** Hilton Worldwide Holdings Inc. (`HLT`) operates an industry-leading 98.9% asset-light global hospitality platform spanning 1,408,417 rooms across 9,620 properties as of Q3 2026. While operational execution is best-in-class—evidenced by Q3 2026 RevPAR (+5.8%) and raised FY2026 Adjusted EBITDA guidance ($4,060M–$4,080M)—shares trade near 52-week highs at 24.2x LTM Adjusted EBITDA and 34.6x FY27E Adjusted EPS in a 4.94% 10-Year Treasury rate regime, capping near-term risk-adjusted upside.",
        "**Record 543,100-room signed pipeline underpins durable 5.5%–6.5% net unit growth (`[ASSUMPTION]`):** Hilton's development pipeline equals 38.6% of existing system supply, with nearly half under construction and >50% outside the U.S. Rapidly scaling conversion flags—led by Spark by Hilton (292 open hotels), Curio, Tapestry, Outset, and Select—mitigate high-rate construction friction and support +7.2% 5-year ex-reimbursement revenue CAGR (`$5,311M` FY26E to `$7,510M` FY31E).",
        "**Hilton Honors loyalty flywheel (243M–270M members) drives high-margin fee compounding:** Strong direct-booking mix (>60%) bypasses 15%–20% OTA commissions, sustains hotel-owner RevPAR Index premiums, and monetizes non-RevPAR spend via American Express co-brand royalties. We project Non-GAAP Adjusted EBITDA expanding from `$4,075M` in FY26E to `$6,085M` in FY31E (+8.3% CAGR) and Adjusted Diluted EPS compounding at +13.8% CAGR (`$9.17` to `$17.51`) aided by `$3.2B–$4.0B` annual buybacks.",
        "**Valuation & key risks warrant patience for a <$290 entry zone:** Blending 50% Intrinsic DCF (15% Perpetuity at `$216.62` + 35% Exit Multiple at `$354.97`, WACC `9.44%`) with 50% Relative Trading Comps (`22.5x` NTM EV/EBITDA = `$384.10`; `31.0x` NTM P/E = `$330.97`) yields `$340.81` (rounded `$341.00`). Key downside risks include 2027 U.S. RevPAR normalization, refinancing `$600M` 2027 notes and `$5.5B` 2029–2030 debt at higher coupons (`3.2x` Net Debt/EBITDA, `-$6.6B` book equity), and MEA/China geopolitical drags.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, bullet_char="■ ", font_size=8.6)

    # Page 1 Bottom Financial & Valuation Summary Table (FY24A, FY25A, FY26E, FY27E, FY28E)
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdrs = ["Metric ($M, except per share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ev_curr = float(ws_comp["F27"].value)
    p1_rows = [
        ["Revenues ex-Reimbursements ($M)"] + [fmt_m(ws_is.cell(11, c).value) for c in p1_cols],
        ["Total GAAP Revenues ($M)"] + [fmt_m(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(25, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(56, c).value) for c in p1_cols],
        ["Adj. EBITDA Margin (% ex-Reimb)"] + [fmt_pct(ws_is.cell(57, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_eps(ws_is.cell(58, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(38, c).value) for c in p1_cols],
        ["EV / Adjusted EBITDA (x)"] + [fmt_mult(ev_curr / float(ws_is.cell(56, c).value)) for c in p1_cols],
        ["P / Adjusted Diluted EPS (x)"] + [fmt_mult(curr_px / float(ws_is.cell(58, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, right_align_from=1, highlight_rows=[3, 6], font_size=7.6,
        title="Table 1 - Financial & Valuation Summary (A = Actual SEC Filings; E = Draft Model Estimates [ASSUMPTION])",
        source="Hilton FY2025 Form 10-K (filed Feb 11, 2026), Q3 2026 Form 10-Q/ER (Oct 27, 2026), internal draft model. Multiples at $369.94 spot."
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(8)
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "Note: Table of Contents updates automatically upon opening in Word or rendering via LibreOffice. All figures, tables, and charts reflect audited SEC filings through Q3 2026 (filed October 27, 2026) and closing market data as of November 27, 2026.", font_size=8.5, italic=True, color=RGB_GRAY)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK OVERVIEW
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_para(doc, "We initiate coverage of Hilton Worldwide Holdings Inc. (Nasdaq: HLT) with a **HOLD** rating and a **12-month target price of $341.00**, representing **-7.8% price return** (-7.7% total return inclusive of a $0.60 annualized dividend) from the November 27, 2026 closing price of **$369.94**. Our rating reflects the tension between an extraordinary fundamental business—a 98.9% asset-light global franchisor with wide network-effect moats and best-in-class unit growth—and a demanding equity valuation (24.2x LTM Adjusted EBITDA, 34.6x FY2027E Adjusted EPS) in a 4.94% 10-Year U.S. Treasury interest-rate environment.")

    add_heading_bar(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Asset-Light Royalty Machine with Structural Margin Superiority:** Following its landmark January 2017 spin-offs of Park Hotels & Resorts (PK) and Hilton Grand Vacations (HGV), 98.9% of Hilton's 1,408,417 rooms operate under capital-light franchise (79.8%) or management (19.1%) agreements with 20–30 year initial terms. Unlike hotel real-estate owners exposed to property-level labor and insurance inflation, Hilton collects gross-room-revenue royalties carrying near-100% incremental segment EBITDA margins, generating a **75.5% LTM Adjusted EBITDA margin** on ex-reimbursement revenues and requiring under 3.5% of ex-reimbursement revenue in PP&E and software CapEx.",
        "**Pillar 2 — Record 543,100-Room Development Pipeline & Conversion Engine:** Hilton's development pipeline expanded 5% YoY to a record **543,100 rooms** (3,869 hotels across 135 countries/territories, equal to 38.6% of existing system rooms) as of September 30, 2026—with nearly half under construction and over half outside the United States. Strategic conversion brands (Spark by Hilton at 292 open properties, Curio, Tapestry, Outset Collection, Select by Hilton) and extended-stay launches (LivSmart Studios, Apartment Collection) allow Hilton to capture ~30%+ of openings via conversions, sustaining **5.2%–6.5% projected NUG** through FY2031E even amid elevated CRE borrowing rates (`[ASSUMPTION]`).",
        "**Pillar 3 — Hilton Honors Loyalty Flywheel & Non-RevPAR Monetization:** With **243 million members** as of year-end 2025 (+15% YoY per FY2025 10-K) scaling toward ~270 million by Q3 2026, Hilton Honors drives >60% system-wide occupancy through direct digital channels, bypassing 15%–20% OTA commissions and delivering +20%–30% RevPAR lift to converting hotel owners. In parallel, Hilton's exclusive U.S. co-branded credit card agreement with American Express delivers predictable, non-RevPAR licensing fees that dampen cyclicality.",
        "**Pillar 4 — Rich Valuation Limits Margin of Safety at $369.94:** With the 10-Year U.S. Treasury yield at **4.94%** (driving a **9.44% gross-debt WACC**), our 5-year Perpetuity Growth DCF (`g = 3.00%`) yields **$216.62/sh** and our Exit Multiple DCF (`20.0x` FY2031E Adjusted EBITDA) yields **$354.97/sh**. Only relative peer multiples (`22.5x` NTM EV/EBITDA = `$384.10`) support prices near spot. Because Hilton relies on debt-funded share repurchases (~$3.5B/yr vs. ~$2.4B FY26E Levered FCF, leaving 3.2x net leverage and -$6.6B book equity), any 2027 RevPAR slowdown or refinancing rate shock poses asymmetric multiple-compression risk toward our **$255 Bear Case**. We recommend disciplined entry below **$290/share**.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, bullet_char="■ ")

    add_chart(doc, "chart_08_pipeline_and_asset_light_mix.png",
              "Figure 2 - Hilton's 98.9% Asset-Light System Mix & Record 543k-Room Development Pipeline vs. Peers",
              "Hilton Q3 2026 Earnings Release (Oct 27, 2026); MAR, IHG, WH, H Q3 2026/FY25 filings & industry trackers.", width_inches=6.0)

    # ==========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Integration of Task 1 Research Prose + Inline Charts)
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW & BUSINESS ANALYSIS (COMPANY 101)", level=1)
    t1_sections = parse_research_sections(RESEARCH_MD)

    chart_inserts_t1 = {
        "1. Company Overview": ("chart_05_system_rooms_and_nug.png",
                                "Figure 3 - Hilton Global System Room Expansion & Net Unit Growth Trajectory (FY22A-FY31E)",
                                "Hilton FY2022-FY2025 Form 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION]."),
        "4. Products & Services": ("chart_06_brand_portfolio_scale.png",
                                   "Figure 4 - Hilton Flagship Brand Portfolio: Open Room Scale & 9M 2026 Comparable RevPAR",
                                   "Hilton Q3 2026 Earnings Release (Form 8-K filed Oct 27, 2026)."),
        "6. Industry Overview": ("chart_07_regional_revpar_q3_2026.png",
                                 "Figure 5 - Regional Comparable Currency-Neutral RevPAR Growth Divergence (Q3 & 9M 2026)",
                                 "Hilton Q3 2026 Form 10-Q & Earnings Release (filed Oct 27, 2026)."),
    }

    for sec_title, sec_lines in t1_sections.items():
        if sec_title.startswith("10. Data Sources"):
            continue  # Placed in Appendix B with clickable hyperlinks!
        add_heading_bar(doc, f"2.{sec_title}", level=2)
        render_md_lines(doc, sec_lines)
        if sec_title in chart_inserts_t1:
            fn, cap, src = chart_inserts_t1[sec_title]
            add_chart(doc, fn, cap, src, width_inches=5.9)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS", level=1)

    add_heading_bar(doc, "3.1 Historical Performance & GAAP vs. Ex-Reimbursement Revenue Distinction", level=2)
    add_para(doc, "Evaluating Hilton's financial trajectory requires explicitly separating **Revenues Excluding Cost Reimbursements** from **Total GAAP Revenues**. Under ASC 606, Hilton records pass-through system fund collections and managed-hotel payroll reimbursements as Cost Reimbursement Revenues ($7,085M in FY2025; $7,511M LTM Q3 2026) and corresponding outlays as Reimbursed Expenses ($7,550M in FY2025; $7,802M LTM Q3 2026). Because Hilton operates system funds on a contractual break-even basis over time, pass-through reimbursements inflate GAAP revenue by ~2.4x and distort GAAP operating margins (22.4% of GAAP revenue vs. **54.4% of Revenues ex-Reimbursements** in FY2025).")
    add_para(doc, "On an economic ex-reimbursement basis, Hilton compounded revenues from **$3,736M in FY2022A to $4,954M in FY2025A (+9.9% CAGR)** and **$5,179M LTM Q3 2026**, powered by high-margin **Franchise and Licensing Fees** ($2,068M to $2,780M in FY2025A, reaching $2,990M LTM Q3 2026). Over the same window, GAAP Operating Income expanded from $2,094M to $2,693M ($3,047M LTM), while **Non-GAAP Adjusted EBITDA** surged +43.3% from **$2,599M in FY2022A to $3,725M in FY2025A** (and **$3,959M LTM Q3 2026**), lifting Adjusted EBITDA margins from **68.9% to 75.5%**.")

    add_chart(doc, "chart_02_revenue_ex_reimb_and_growth.png",
              "Figure 6 - Hilton Revenues Excluding Cost Reimbursements & YoY Growth (FY22A-FY31E)",
              "Hilton FY2023/FY2025 Form 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].", width_inches=5.9)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Operating Revenue Mix by Stream (Excl. Pass-Through Reimbursements, FY22A-FY31E)",
              "Hilton FY2023/FY2025 10-Ks (Note 18), internal draft model [ASSUMPTION].", width_inches=5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Total GAAP Revenue by Geography: U.S. vs. International (FY22A-FY31E)",
              "Hilton FY2023/FY2025 Form 10-K Note 18, internal draft model [ASSUMPTION].", width_inches=5.9)

    add_heading_bar(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_para(doc, "Our Base Case anchors FY2026E directly on management's raised October 27, 2026 guidance midpoint (**+4.25% RevPAR**, **6.5% NUG**, **$4,075M Adjusted EBITDA** vs. $4,060M–$4,080M guide, **$1,921M GAAP Net Income attr.** vs. $1,910M–$1,924M guide, **$8.43 GAAP EPS**, and **$3.50B capital return**) and models five full forward years (`FY2027E–FY2031E`) as follows:")
    assump_bullets = [
        "**System Net Unit Growth (NUG):** Gradually moderates from **6.5% (FY26E)** to **6.2% (FY27E)**, **6.0% (FY28E)**, **5.8% (FY29E)**, **5.5% (FY30E)**, and **5.2% (FY31E)**, expanding Hilton's global footprint to **1,902.5k rooms** by FY2031E (+5.7% 5Y CAGR) off its 543.1k-room pipeline.",
        "**Comparable RevPAR & Royalty Yield:** System-wide comparable RevPAR normalizes from **+4.25% (FY26E)** to **+2.8% (FY27E)** post-World Cup, stabilizing at **+2.5%–3.0%** long-term. Franchise & Licensing Fees compound at **~9.2% CAGR (FY26E–FY31E)** driven by NUG + RevPAR + **50–60 bps annual effective royalty rate and Amex co-brand yield expansion**.",
        "**Operating Leverage & SBC Treatment:** G&A (inclusive of GAAP Share-Based Compensation) scales from **8.0%** of ex-reimbursement revenue in FY26E down to **7.0%** by FY31E, while Ownership operating expenses hold **87.5%–88.5%** of Ownership revenue. Crucially, **SBC ($204M in FY26E, ~3.6% of ex-reimb revenue) is retained as a real economic expense** inside GAAP EBIT and DCF Unlevered FCF; Non-GAAP Adjusted EBITDA reconciles SBC, CAC amortization, and FF&E reserves transparently.",
        "**Interest Refinancing, Taxes & Capital Allocation:** Normalized effective tax rate is modeled at **26.5%** (FY27E–FY31E). Weighted-average debt interest cost steps up gradually from **5.45% to 5.70%** as legacy 2027–2030 notes (3.6%–4.9%) refinance in a ~5% Treasury market. CapEx remains asset-light (**1.6% PP&E + 1.6%–1.7% software**), Key Money moderates from **4.2% to 3.5%** of ex-reimbursement revenue, and annual share repurchases of **$3.2B–$4.0B** (partially funded by $600M/yr incremental debt) reduce diluted shares from **228M (FY26E)** to **191M (FY31E)** while gradually de-leveraging Net Debt/Adjusted EBITDA from **3.1x to 2.3x**.",
    ]
    for ab in assump_bullets:
        add_bullet(doc, ab)

    # Full Consolidated Income Statement Summary Table (Extracted live from Excel)
    is_cols = [3, 4, 5, 7, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value for c in is_cols]
    is_table_rows = [
        ["Franchise & Licensing Fees"] + [fmt_m(ws_is.cell(6, c).value) for c in is_cols],
        ["Base & Incentive Mgmt Fees"] + [fmt_m(ws_is.cell(7, c).value + ws_is.cell(8, c).value) for c in is_cols],
        ["Ownership & Other Revenues"] + [fmt_m(ws_is.cell(9, c).value + ws_is.cell(10, c).value) for c in is_cols],
        ["**Revenues ex-Reimbursements**"] + [fmt_m(ws_is.cell(11, c).value) for c in is_cols],
        ["Cost Reimbursements (Pass-Through)"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["**Total GAAP Revenues**"] + [fmt_m(ws_is.cell(13, c).value) for c in is_cols],
        ["OpEx ex-Reimbursements"] + [fmt_m(ws_is.cell(21, c).value) for c in is_cols],
        ["Reimbursed Expenses"] + [fmt_m(ws_is.cell(22, c).value) for c in is_cols],
        ["**GAAP Operating Income (EBIT)**"] + [fmt_m(ws_is.cell(25, c).value) for c in is_cols],
        ["Interest Expense & Non-Op, Net"] + [fmt_m(ws_is.cell(30, c).value + ws_is.cell(32, c).value) for c in is_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(34, c).value) for c in is_cols],
        ["**Net Income (Attr. to Hilton)**"] + [fmt_m(ws_is.cell(38, c).value) for c in is_cols],
        ["**Non-GAAP Adjusted EBITDA**"] + [fmt_m(ws_is.cell(56, c).value) for c in is_cols],
        ["Adj. EBITDA Margin (% ex-Reimb)"] + [fmt_pct(ws_is.cell(57, c).value) for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(45, c).value) for c in is_cols],
        ["**Adjusted Diluted EPS ($)**"] + [fmt_eps(ws_is.cell(58, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_table_rows, right_align_from=1, highlight_rows=[3, 8, 12, 15], font_size=6.8,
        title="Table 2 - Consolidated Income Statement & Adjusted EBITDA Reconciliation (FY2023A–FY2031E)",
        source="Hilton FY2025 Form 10-K, Q3 2026 Form 10-Q/ER, `Income Statement` tab of HLT_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_ebit_and_adj_ebitda_margins.png",
              "Figure 9 - GAAP EBIT vs. Non-GAAP Adjusted EBITDA & Margin Trajectory (FY22A-FY31E)",
              "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION].", width_inches=5.9)
    add_chart(doc, "chart_11_eps_compounding.png",
              "Figure 10 - GAAP vs. Non-GAAP Adjusted Diluted EPS Compounding (FY22A-FY31E)",
              "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION].", width_inches=5.9)

    add_heading_bar(doc, "3.3 Cash Flow, Negative Book Equity & Debt Profile", level=2)
    add_para(doc, "Hilton's cash generation is exceptionally capital-light: Operating Cash Flow reached **$2,129M in FY2025A** (and **$1,944M Levered FCF** after $185M total PP&E and software CapEx), projected to climb to **$2,443M in FY2026E** and **$3,979M by FY2031E** (~65% FCF-to-Adjusted EBITDA conversion). Because Hilton has returned over $10.4B via share buybacks since FY2022 (and targets ~$3.5B in FY2026), **GAAP Stockholders' Equity stands at a deficit of $(6,593)M** as of September 30, 2026 ($17,044M treasury stock at cost). Rather than signaling operational distress, negative book equity reflects aggressive capital return; however, incremental borrowing lifted principal gross debt to **$13,453M (3.2x Net Debt/Adjusted EBITDA)** with **$600M maturing in April 2027** and **$5,469M across 2029–2030**.")

    add_chart(doc, "chart_12_fcf_and_capital_return.png",
              "Figure 11 - Levered FCF vs. Shareholder Capital Returns & Diluted Share Count Reduction (FY22A-FY31E)",
              "Hilton FY2023/FY2025 10-Ks, Q3 2026 ER, `Cash Flow Statement` tab [ASSUMPTION].", width_inches=5.9)
    add_chart(doc, "chart_26_debt_maturity_and_leverage.png",
              "Figure 12 - Principal Debt Maturity Wall ($13.1B Notes/Term Loan) & Net Leverage Path",
              "Hilton Q3 2026 Form 10-Q Note 4 & `Balance Sheet` tab [ASSUMPTION].", width_inches=5.9)

    add_heading_bar(doc, "3.4 Bear / Base / Bull Scenario Analysis [ASSUMPTION]", level=2)
    scen_hdrs = ["Scenario Parameter / Output", "Bear Case (25%)", "Base Case (55%)", "Bull Case (20%)"]
    scen_rows = [
        ["FY2027E Comparable RevPAR Growth", "-1.5% (Macro Slowdown)", "+2.8% (Normalized)", "+4.2% (Corp./Group Boom)"],
        ["FY2027E–FY2031E Avg. Net Unit Growth (NUG)", "4.5% / yr", "5.7% / yr", "6.7% / yr"],
        ["FY2027E–FY2031E Rev ex-Reimb CAGR", "+4.2%", "+7.2%", "+10.3%"],
        ["FY2031E Non-GAAP Adjusted EBITDA ($M)", "$4,900", "$6,085", "$7,280"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA", "2.50% / 17.0x", "3.00% / 20.0x", "3.50% / 22.5x"],
        ["**12-Month Implied Target Price ($/sh)**", "**$255.00**", "**$341.00**", "**$445.00**"],
        ["Implied Upside / (Downside) vs. $369.94", "-31.1%", "-7.8%", "+20.3%"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_rows, right_align_from=1, highlight_rows=[5], font_size=8.2,
        title="Table 3 - Bear / Base / Bull Scenario Comparison (FY2026E–FY2031E & 12-Month Targets)",
        source="`Scenarios` and `Valuation Summary` tabs of HLT_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_ebitda_comparison.png",
              "Figure 13 - Bear / Base / Bull Non-GAAP Adjusted EBITDA Trajectories (FY26E-FY31E)",
              "Internal draft scenario model (`Scenarios` tab) [ASSUMPTION].", width_inches=5.8)

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS & TARGET PRICE DERIVATION", level=1)
    add_para(doc, "We value Hilton using a **50% Intrinsic DCF / 50% Relative Trading Comparables** framework anchored to November 27, 2026 market pricing ($369.94) and Q3 2026 balance-sheet actuals. Precedent M&A transactions receive **0% weight** given the low probability of a strategic takeover of an $83 billion market-cap leader.")

    # WACC Table
    add_heading_bar(doc, "4.1 Gross-Capitalization WACC Build (9.44%)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX Nov 27, 2026)", f"{float(ws_wacc['B6'].value)*100:.2f}%", "Primary market data (Yahoo Finance ^TNX 4.936%)"],
        ["Equity Beta (5-Year Monthly)", f"{float(ws_wacc['B7'].value):.2f}x", "Yahoo Finance 5Y monthly beta (1.071; MAR 1.14, IHG 0.96)"],
        ["Equity Risk Premium (ERP)", f"{float(ws_wacc['B8'].value)*100:.2f}%", "Institutional U.S. implied ERP [ASSUMPTION]"],
        ["**Cost of Equity (Ke = Rf + Beta × ERP)**", f"**{float(ws_wacc['B9'].value)*100:.2f}%**", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{float(ws_wacc['B12'].value)*100:.2f}% / {float(ws_wacc['B13'].value)*100:.1f}%", "5.50%-5.65% notes/TL + ~80bps spread; 26.5% tax rate"],
        ["**After-Tax Cost of Debt**", f"**{float(ws_wacc['B14'].value)*100:.2f}%**", "Kd × (1 - Tax Rate)"],
        ["Equity Weight (E / (E+D+P)) — Diluted Mkt Cap $83,053M", f"{float(ws_wacc['B24'].value)*100:.2f}%", "224.504M TSM diluted shares × $369.94"],
        ["Debt Weight (D / (E+D+P)) — Principal Gross Debt $13,453M", f"{float(ws_wacc['B25'].value)*100:.2f}%", "Q3'26 principal debt incl. finance leases; Preferred = $0 (0.0%)"],
        ["**Weighted Average Cost of Capital (WACC)**", f"**{wacc_pct:.2f}%**", "Gross-capitalization (E+D+P) WACC; NCI deducted in equity bridge"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows, right_align_from=1,
        highlight_rows=[3, 5, 8], font_size=8.0,
        title="Table 4 - Gross-Capitalization WACC Calculation (`WACC` Tab)",
        source="Yahoo Finance (Nov 27, 2026), Hilton Q3 2026 Form 10-Q, `WACC` tab of HLT_Financial_Model_2026-11-28.xlsx."
    )

    # DCF Bridge Table
    add_heading_bar(doc, "4.2 Five-Year DCF Analysis (FY2027E–FY2031E)", level=2)
    add_para(doc, "Our 5-year DCF discounts FY2027E–FY2031E Unlevered Free Cash Flows (`$3,148M → $4,361M`, keeping SBC as a real expense and deducting PP&E CapEx, capitalized software, and key money) using mid-year periods (`0.5–4.5`). Perpetuity Growth Terminal Value (`g = 3.00%`) is discounted consistently at `(1+WACC)^4.5`, while Exit Multiple Terminal Value (`20.0x FY31E Adjusted EBITDA`) is discounted strictly at end-of-year `(1+WACC)^5.0`. Notably, PV of Terminal Value equals **75.7%** of EV under Perpetuity Growth—above the 50%–70% mature-company diagnostic benchmark; rather than artificially tuning WACC or `g`, we disclose this growth-weighted TV concentration and cross-check via Exit Multiple TV and Trading Comps.")

    dcf_rows = [
        ["PV of Explicit UFCFs (FY2027E–FY2031E, Mid-Year)", fmt_m(ws_dcf["C31"].value), fmt_m(ws_dcf["D31"].value), fmt_m(ws_dcf["E31"].value)],
        ["Undiscounted Terminal Value (FY2031E)", fmt_m(ws_dcf["C32"].value), fmt_m(ws_dcf["D32"].value), fmt_m(ws_dcf["E32"].value)],
        ["PV of Terminal Value (t=4.5 Perp / t=5.0 Exit Mult)", fmt_m(ws_dcf["C33"].value), fmt_m(ws_dcf["D33"].value), fmt_m(ws_dcf["E33"].value)],
        ["**Implied Enterprise Value (EV)**", fmt_m(ws_dcf["C34"].value), fmt_m(ws_dcf["D34"].value), fmt_m(ws_dcf["E34"].value)],
        ["Memo: PV of TV % of EV / Implied FY31E Exit Multiple", f"{float(ws_dcf['C35'].value)*100:.1f}% / {float(ws_dcf['C36'].value):.1f}x", f"{float(ws_dcf['D35'].value)*100:.1f}% / {float(ws_dcf['D36'].value):.1f}x", f"{float(ws_dcf['E35'].value)*100:.1f}% / {float(ws_dcf['E36'].value):.1f}x"],
        ["Less: Total Gross Debt (Principal, Q3'26)", fmt_m(ws_dcf["C37"].value), fmt_m(ws_dcf["D37"].value), fmt_m(ws_dcf["E37"].value)],
        ["Less: Preferred Stock & NCI ($34M)", fmt_m(ws_dcf["C38"].value), fmt_m(ws_dcf["D38"].value), fmt_m(ws_dcf["E38"].value)],
        ["Plus: Unrestricted Cash & Equivalents (Q3'26)", fmt_m(ws_dcf["C39"].value), fmt_m(ws_dcf["D39"].value), fmt_m(ws_dcf["E39"].value)],
        ["**Implied Equity Value ($M)**", fmt_m(ws_dcf["C40"].value), fmt_m(ws_dcf["D40"].value), fmt_m(ws_dcf["E40"].value)],
        ["Fully Diluted Shares Outstanding (TSM, M)", f"{float(ws_dcf['C43'].value):.2f}", f"{float(ws_dcf['D43'].value):.2f}", f"{float(ws_dcf['E43'].value):.2f}"],
        ["**Implied Share Price ($/share)**", fmt_eps(ws_dcf["C44"].value), fmt_eps(ws_dcf["D44"].value), fmt_eps(ws_dcf["E44"].value)],
        ["Implied Upside / (Downside) vs. $369.94", fmt_pct(ws_dcf["C45"].value), fmt_pct(ws_dcf["D45"].value), fmt_pct(ws_dcf["E45"].value)],
    ]
    add_styled_table(
        doc, ["DCF Valuation Bridge ($M, except per share)", "Perpetuity (g=3.0%)", "Exit Mult (20.0x)", "50/50 Blended DCF"],
        dcf_rows, right_align_from=1, highlight_rows=[3, 8, 10], font_size=8.0,
        title="Table 5 - DCF Enterprise Value to Equity Value Bridge (`DCF` Tab)",
        source="`DCF` tab of HLT_Financial_Model_2026-11-28.xlsx & Q3 2026 Form 10-Q."
    )

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 14 - DCF 5x5 Sensitivity Heatmaps: WACC vs. Terminal Growth (g) & WACC vs. Exit EV/EBITDA",
              "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity grids) [ASSUMPTION].", width_inches=6.0)
    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 15 - DCF Enterprise Value to Implied Equity Value Bridge Waterfall (Exit Multiple Base)",
              "Internal draft DCF model (`DCF` tab) & Q3 2026 Form 10-Q debt/cash balances.", width_inches=5.9)

    # Comparable Companies Table
    add_heading_bar(doc, "4.3 Comparable Company Analysis", level=2)
    add_para(doc, "Across five pure-play public hotel franchisors (`MAR`, `IHG`, `H`, `WH`, `CHH`) and two adjacent travel platforms (`ABNB`, `BKNG`), Hilton commands the highest LTM EBITDA margin (**76.4%** on ex-reimbursement revenue) and fastest organic unit growth among mega-caps. However, at **24.2x LTM EV/Adjusted EBITDA** and **34.6x NTM P/Adjusted EPS**, Hilton already trades above the primary hotel peer median (**22.8x EV/EBITDA**, **26.4x NTM P/E**) and at a premium to Marriott's 31.2x forward P/E.")

    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap ($M)", "EV ($M)", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "NTM P/E"]
    comp_rows = []
    hl_comp = []
    for idx_r, r in enumerate([6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 18, 19, 27]):
        nm = ws_comp.cell(r, 1).value
        tk = ws_comp.cell(r, 2).value
        lbl = f"{nm} ({tk})" if tk else nm
        px = fmt_eps(ws_comp.cell(r, 3).value) if ws_comp.cell(r, 3).value else "-"
        comp_rows.append([
            lbl, px,
            fmt_m(ws_comp.cell(r, 4).value), fmt_m(ws_comp.cell(r, 6).value),
            fmt_pct(ws_comp.cell(r, 9).value), fmt_mult(ws_comp.cell(r, 10).value),
            fmt_mult(ws_comp.cell(r, 11).value), fmt_mult(ws_comp.cell(r, 12).value),
        ])
        if r in (13, 27):
            hl_comp.append(idx_r)
    add_styled_table(
        doc, comp_hdrs, comp_rows, right_align_from=1, highlight_rows=hl_comp, font_size=7.4,
        title="Table 6 - Comparable Companies Valuation & Statistical Summary (`Comparable Companies` Tab)",
        source="Yahoo Finance market data as of Nov 27, 2026 (USD-normalized EV = Market Cap + Debt - Cash) & HLT live model."
    )

    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 16 - Peer Benchmarking Scatter: EBITDA Margin (%) vs. LTM EV/EBITDA Multiple",
              "Yahoo Finance market data (Nov 27, 2026) & `Comparable Companies` tab.", width_inches=5.9)
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 17 - Hospitality & Travel Peer Multiples: LTM EV/EBITDA & NTM P/E",
              "Yahoo Finance market data as of Nov 27, 2026 & `Comparable Companies` tab.", width_inches=6.0)

    # Valuation Summary & Football Field
    add_heading_bar(doc, "4.4 Valuation Reconciliation, Target Price & Catalysts", level=2)
    val_rows = []
    for r in [15, 16, 17, 18, 19, 20]:
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_eps(ws_val.cell(r, 2).value),
            fmt_eps(ws_val.cell(r, 3).value),
            fmt_eps(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_eps(ws_val.cell(r, 6).value),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)"],
        val_rows, right_align_from=1, highlight_rows=[4], font_size=8.0,
        title="Table 7 - Blended 12-Month Target Price Reconciliation (50% DCF / 50% Comps)",
        source="`Valuation Summary` tab of HLT_Financial_Model_2026-11-28.xlsx. Precedent M&A assigned 0% weight."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 18 - Hilton Worldwide Holdings (HLT) Valuation Football Field vs. Current & Target Price",
              "`Valuation Summary` tab of HLT_Financial_Model_2026-11-28.xlsx & Nov 27, 2026 market pricing [ASSUMPTION].", width_inches=6.0)

    add_para(doc, "**Key Catalysts Over the Next 12 Months:** (1) **Q4 2026 Earnings & FY2027 Guidance (February 2027)** testing whether FY27 RevPAR outlook beats CoStar's ~2.1% industry forecast; (2) **April 2027 $600M Senior Notes Refinancing** setting incremental coupon spread in a ~5% Treasury market; (3) **Conversion & Extended-Stay Ramp** across Spark (292 open), Outset, Select, Apartment Collection, and LivSmart Studios; and (4) **2027 FOMC Rate Path** where every -50 bps move in 10-Year yields adds ~$20–$25/sh to intrinsic DCF value.")

    # ==========================================================================
    # APPENDICES (A: Extended BS & CF Tables, B: Data Sources w/ Hyperlinks, C: Mandatory Disclosures)
    # ==========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES", level=1)

    # Cash Flow Summary Table
    cf_cols = [3, 4, 5, 7, 8, 9, 10, 11, 12]
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value for c in cf_cols]
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in cf_cols],
        ["D&A + CAC Amortization + SBC"] + [fmt_m(ws_cf.cell(7, c).value + ws_cf.cell(8, c).value + ws_cf.cell(9, c).value) for c in cf_cols],
        ["Key Money (CAC Paid, Net)"] + [fmt_m(ws_cf.cell(10, c).value) for c in cf_cols],
        ["Working Capital, Def. Rev & Loyalty"] + [fmt_m(sum(ws_cf.cell(rr, c).value for rr in range(11, 17))) for c in cf_cols],
        ["**Cash Flow from Operations (CFO)**"] + [fmt_m(ws_cf.cell(17, c).value) for c in cf_cols],
        ["Total CapEx (PP&E + Cap. Software)"] + [fmt_m(-ws_cf.cell(37, c).value) for c in cf_cols],
        ["**Levered Free Cash Flow (FCF)**"] + [fmt_m(ws_cf.cell(38, c).value) for c in cf_cols],
        ["Net Debt Borrowings / (Repayments)"] + [fmt_m(ws_cf.cell(26, c).value) for c in cf_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(27, c).value) for c in cf_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(28, c).value) for c in cf_cols],
        ["**Ending Cash & Restricted Cash**"] + [fmt_m(ws_cf.cell(34, c).value) for c in cf_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, right_align_from=1, highlight_rows=[4, 6, 10], font_size=6.8,
        title="Table A1 - Consolidated Statement of Cash Flows Summary (FY2023A–FY2031E)",
        source="`Cash Flow Statement` tab of HLT_Financial_Model_2026-11-28.xlsx [ASSUMPTION]."
    )

    # Balance Sheet Summary Table
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in cf_cols]
    bs_rows = [
        ["Cash & Equivalents (Unrestricted)"] + [fmt_m(ws_bs.cell(6, c).value) for c in cf_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in cf_cols],
        ["Goodwill & Indefinite-Lived Brands"] + [fmt_m(ws_bs.cell(11, c).value + ws_bs.cell(12, c).value) for c in cf_cols],
        ["Mgmt/Fran. Contracts, PP&E & Other NCA"] + [fmt_m(sum(ws_bs.cell(rr, c).value for rr in [13, 14, 15, 16])) for c in cf_cols],
        ["**Total Assets**"] + [fmt_m(ws_bs.cell(18, c).value) for c in cf_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in cf_cols],
        ["Long-Term Debt (Carrying Value)"] + [fmt_m(ws_bs.cell(28, c).value) for c in cf_cols],
        ["Total Non-Current Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in cf_cols],
        ["**Total Liabilities**"] + [fmt_m(ws_bs.cell(31, c).value) for c in cf_cols],
        ["Treasury Stock, at Cost (Buybacks)"] + [fmt_m(ws_bs.cell(35, c).value) for c in cf_cols],
        ["**Total Equity / (Stockholders' Deficit)**"] + [fmt_m(ws_bs.cell(40, c).value) for c in cf_cols],
        ["**Balance Check (Assets - L&E = $0)**"] + [fmt_m(ws_bs.cell(42, c).value) for c in cf_cols],
        ["Memo: Principal Gross Debt"] + [fmt_m(ws_bs.cell(45, c).value) for c in cf_cols],
        ["Memo: Net Debt / Adjusted EBITDA (x)"] + [fmt_mult(ws_bs.cell(47, c).value) for c in cf_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, right_align_from=1, highlight_rows=[4, 8, 10, 11], font_size=6.8,
        title="Table A2 - Consolidated Balance Sheet & Leverage Summary (FY2023A–FY2031E)",
        source="`Balance Sheet` tab of HLT_Financial_Model_2026-11-28.xlsx [ASSUMPTION]. Negative equity driven by accumulated share repurchases."
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks!)
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    add_para(doc, "All historical financial statements, operating KPIs, executive biographies, and balance-sheet figures in this report are sourced directly from primary SEC EDGAR filings (CIK 0001585689) and verified market feeds:", space_after=4)

    sources_links = [
        ("Hilton Worldwide Holdings Inc. FY2025 Form 10-K (filed February 11, 2026)", "https://www.sec.gov/Archives/edgar/data/1585689/000158568926000007/hlt-20251231.htm"),
        ("Hilton Worldwide Holdings Inc. Q3 2026 Form 10-Q (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1585689/000158568926000054/hlt-20260930.htm"),
        ("Hilton Worldwide Holdings Inc. Q3 2026 Earnings Release, Form 8-K Ex. 99.1 (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1585689/000158568926000049/q32026earningsrelease.htm"),
        ("Hilton Worldwide Holdings Inc. 2026 Definitive Proxy Statement, Form DEF 14A (filed April 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1585689/000158568926000023/hlt-20260401.htm"),
        ("Hilton Worldwide Holdings Inc. FY2023 Form 10-K (filed February 7, 2024)", "https://www.sec.gov/Archives/edgar/data/1585689/000158568924000027/hlt-20231231.htm"),
        ("Hilton Investor Relations Portal (Earnings Releases, Webcasts & Presentations)", "https://ir.hilton.com/"),
        ("RisingTrends Hotel Industry Trends 2027 (Lodging Econometrics, CoStar, HOTREC & IATA data, Nov 5, 2026)", "https://www.risingtrends.co/blog/hotel-industry-trends"),
        ("Hospitality Today — Soft-Brand Conversion Performance Study (Oct 23, 2026)", "https://www.hospitality.today/article/before-you-sign-what-a-soft-brand-actually-sends-your-hotel"),
    ]
    for label, url in sources_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22); p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(3)
        rb = p.add_run("• "); rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)
    add_bullet(doc, "Market Pricing, Historical Share Returns, 10-Year U.S. Treasury Yield (^TNX), and Peer Valuation Data: Yahoo Finance (`yfinance` API) for HLT, MAR, IHG, H, WH, CHH, ABNB, BKNG, ^GSPC, and ^TNX as of market close November 27, 2026.", font_size=9.0)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions without independent human review.",
        "**Not Investment Advice:** This draft is provided solely for internal research and analytical review purposes. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, financial instrument, or investment strategy.",
        "**Data Sources, Assumptions & Non-GAAP Reconciliation Notice:** Historical financial figures are extracted from primary SEC filings cited in Appendix B. All forward financial projections, scenario parameters, WACC inputs, and target valuation multiples represent illustrative analyst assumptions (`[ASSUMPTION]`) subject to verification and revision. Any unverified data point is explicitly tagged `[UNSOURCED]`. GAAP and Non-GAAP metrics (specifically GAAP Total Revenues vs. Revenues ex-Cost Reimbursements, GAAP EBIT vs. Non-GAAP Adjusted EBITDA, and GAAP vs. Adjusted Diluted EPS) are explicitly separated and reconciled throughout this report and its accompanying financial model (`HLT_Financial_Model_2026-11-28.xlsx`).",
        "**Standardized Rating Definitions:** Buy = 12-month expected total return `>= +15.0%`; Hold = 12-month expected total return between `-10.0%` and `+15.0%`; Sell = 12-month expected total return `<= -10.0%`.",
    ]
    for dtxt in disc_items:
        add_para(doc, dtxt, space_after=5, font_size=8.8)

    # Mandatory Review Sign-Off Box
    sign_rows = [
        ["Lead Research Analyst:", "[ANALYST NAME — REVIEW REQUIRED]", "Date:", "[DATE]"],
        ["Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]", "Status:", "DRAFT — INTERNAL REVIEW ONLY"],
    ]
    add_styled_table(doc, ["Review Role", "Sign-Off Placeholder", "Field", "Status"], sign_rows, right_align_from=99, font_size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled Initiating Coverage DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()
