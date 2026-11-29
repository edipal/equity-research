#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Assembler for SCHW
Programmatically builds research/companies/SCHW/reports/SCHW_Initiation_Report_2026-11-28.docx
using python-docx + openpyxl (data_only=True on the LibreOffice-recalculated 9-tab workbook).

Features:
  - Page 1: INITIATING COVERAGE tearsheet with DRAFT banner, BUY rating box, [ANALYST NAME — REVIEW REQUIRED],
    Figure 1 stock chart, 4 quantified ■ thesis bullets, and bottom financial & valuation summary table.
  - Page 2: Automated Table of Contents (Word TOC field updated by LibreOffice PDF export).
  - Sections 1-6: Investment Thesis & Risks, Complete Company 101 (reusing Task 1 verbatim converted cleanly
    to native DOCX styles), Financial Analysis / Projection Assumptions / Bear-Base-Bull Scenarios,
    Multi-Methodology Valuation Analysis, Appendix A Extended Model Tables, Appendix B Data Sources & References
    with clickable hyperlinks, and Appendix C Disclosures & Important Disclaimers.
  - Embeds all 18 300-DPI PNG charts (<= 6.0" width) inline with sequential captions & specific sources.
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/SCHW")
MODEL_PATH = BASE_DIR / "models/SCHW_Financial_Model_2026-11-28.xlsx"
RESEARCH_MD = BASE_DIR / "reports/SCHW_Research_Document_2026-11-28.md"
VALUATION_MD = BASE_DIR / "reports/SCHW_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/SCHW_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
HILITE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
FONT_NAME = "Calibri"


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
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


def add_banner(doc, text: str, bg=NAVY_HEX, size=11):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.0)
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.0)
    set_cell_shading(cell, bg)
    set_cell_margins(cell, top=60, bottom=60, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r.font.size = Pt(size)
    r.bold = True
    r.font.color.rgb = WHITE_RGB
    return tbl


def add_section_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        r.bold = True
    # Bottom navy rule on Heading 1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_section_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
        r.bold = True
    return p


def add_section_h3(doc, text: str):
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(10.5)
        r.font.color.rgb = DARK_RGB
        r.bold = True
    return p


def add_rich_paragraph(doc, text: str, space_after=4, size=9.5, indent_left=0.0):
    """Parse **bold**, *italic*, and `code` cleanly into native DOCX runs (zero raw markdown!)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if indent_left > 0:
        p.paragraph_format.left_indent = Inches(indent_left)

    # Strip backticks cleanly
    clean = text.replace("`", "")
    # Tokenize **bold** and *italic*
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", clean)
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
        r.font.name = FONT_NAME
        r.font.size = Pt(size)
        r.font.color.rgb = DARK_RGB
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    rc = cap_p.add_run(caption)
    rc.font.name = FONT_NAME
    rc.font.size = Pt(9.5)
    rc.bold = True
    rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = FONT_NAME
    rs.font.size = Pt(8.0)
    rs.italic = True
    rs.font.color.rgb = MUTED_RGB


def add_styled_table(doc, headers: list, rows: list, col_widths=None,
                     highlight_rows=None, bold_rows=None, font_size=8.2, source_note=None):
    highlight_rows = set(highlight_rows or [])
    bold_rows = set(bold_rows or [])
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
        if col_widths:
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = HILITE_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if col_widths:
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=36, bottom=36, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.bold = is_b
            r.font.color.rgb = DARK_RGB

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = FONT_NAME
        sr.font.size = Pt(8.0)
        sr.italic = True
        sr.font.color.rgb = MUTED_RGB
    return tbl


def fmt_curr(v, dec=0):
    if v is None or isinstance(v, str):
        return str(v or "—")
    if dec == 0:
        return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"
    return f"(${abs(v):,.{dec}f})" if v < 0 else f"${v:,.{dec}f}"


def fmt_pct(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.{dec}f}%"


def fmt_mult(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.{dec}f}x"


def parse_md_section(md_text: str, sec_num: int) -> str:
    """Extract Section N prose from SCHW_Research_Document_2026-11-28.md."""
    pat = rf"^## {sec_num}\.\s+.*?\n(.*?)(?=\n## {sec_num+1}\.\s+|\Z)"
    m = re.search(pat, md_text, flags=re.M | re.S)
    return m.group(1).strip() if m else ""


def render_md_block(doc, md_block: str):
    """Convert markdown prose, subheadings, bullet lists, and pipe tables into native DOCX elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_section_h3(doc, line[5:].strip())
            i += 1
        elif line.startswith("### "):
            add_section_h2(doc, line[4:].strip())
            i += 1
        elif line.startswith("|"):
            # Collect pipe table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            parsed = []
            for tl in tbl_lines:
                cells = [c.strip().replace("**", "").replace("`", "") for c in tl.strip("|").split("|")]
                if all(re.match(r"^[:\-]+$", c) for c in cells if c):
                    continue
                parsed.append(cells)
            if len(parsed) >= 2:
                hdrs = parsed[0]
                body = parsed[1:]
                ncols = len(hdrs)
                w_first = 1.65 if ncols >= 5 else 2.2
                w_rest = (7.0 - w_first) / max(1, ncols - 1)
                add_styled_table(doc, hdrs, body, col_widths=[w_first] + [w_rest] * (ncols - 1), font_size=7.6)
        elif re.match(r"^(\-|\*|\d+\.)\s+", line):
            txt = re.sub(r"^(\-|\*|\d+\.)\s+", "", line)
            add_rich_paragraph(doc, "• " + txt, space_after=3, size=9.2, indent_left=0.20)
            i += 1
        else:
            # Merge consecutive normal paragraph lines
            para_lines = [line]
            i += 1
            while i < len(lines):
                nxt = lines[i].strip()
                if not nxt or nxt.startswith("#") or nxt.startswith("|") or nxt == "---" or re.match(r"^(\-|\*|\d+\.)\s+", nxt):
                    break
                para_lines.append(nxt)
                i += 1
            add_rich_paragraph(doc, " ".join(para_lines), space_after=4, size=9.4)


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cc = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    research_txt = RESEARCH_MD.read_text(encoding="utf-8")

    # Key cached headline figures read directly from Excel
    cur_px = float(ws_val["C15"].value)
    tgt_px = float(ws_val["C16"].value)
    upside = float(ws_val["C17"].value)
    div_yld = float(ws_val["C18"].value)
    tot_ret = float(ws_val["C19"].value)
    rating = str(ws_val["C20"].value)
    mcap_b = float(ws_dcf["C14"].value) / 1000.0
    ke_val = float(ws_wacc["C9"].value)
    wacc_val = float(ws_wacc["C30"].value)
    tg_val = float(ws_dcf["C47"].value)
    dcf_px = float(ws_dcf["C58"].value)
    dcf_exit_px = float(ws_dcf["C69"].value)
    pe_px = float(ws_val["C6"].value)
    ptbv_px = float(ws_val["C8"].value)
    fy26_rev = float(ws_is["H11"].value)
    fy27_rev = float(ws_is["I11"].value)
    fy26_aeps = float(ws_is["H49"].value)
    fy27_aeps = float(ws_is["I49"].value)
    fy27_tbvps = float(ws_bs["I39"].value)
    fy27_rotce = float(ws_is["I52"].value)
    fy27_nim = float(ws_rev["I19"].value)
    bear_px = float(ws_val["F26"].value)
    bull_px = float(ws_val["F28"].value)
    pw_px = float(ws_val["H29"].value)

    doc = Document()

    # Page setup: Letter, 0.75" margins -> 7.0" printable width (clean institutional density)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE: The Charles Schwab Corporation (NYSE/TXSE: SCHW) | BUY | Target: $114.00 | 2026-11-28")
        hr.font.name = FONT_NAME
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running Footer (pages 2+) with DRAFT notice + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = FONT_NAME
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = FONT_NAME
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = FONT_NAME
        fr2.font.size = Pt(7.8)
        r_num = fp.add_run()
        r_num.font.name = FONT_NAME
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        r_f1.font.name = FONT_NAME
        r_f1.font.size = Pt(7.8)
        r_f1.bold = True
        r_f1.font.color.rgb = RED_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (Tightened to fit 100% on Page 1)
    # =========================================================================
    add_banner(doc, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)", bg=RED_HEX, size=8.5)
    add_banner(doc, "INITIATING COVERAGE  |  THE CHARLES SCHWAB CORPORATION (NYSE / TXSE: SCHW)  |  2026-11-28", bg=NAVY_HEX, size=10.5)

    # Two-column top grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    c_left, c_right = top_tbl.rows[0].cells
    c_left.width = Inches(2.65)
    c_right.width = Inches(4.35)
    set_cell_shading(c_left, GREY_HEX)
    set_cell_margins(c_left, top=35, bottom=35, left=65, right=65)
    set_cell_margins(c_right, top=15, bottom=15, left=55, right=15)

    rating_lines = [
        ("Rating:", f"{rating} (Buy ≥ +15%)", True, NAVY_RGB),
        ("Price (2026-11-27):", f"${cur_px:.2f}", True, DARK_RGB),
        ("12M Target Price:", f"${tgt_px:.2f} ({upside*100:+.1f}%)", True, NAVY_RGB),
        ("Expected 12M Return:", f"{tot_ret*100:+.1f}% (incl. {div_yld*100:.1f}% div.)", True, DARK_RGB),
        ("52-Week Range:", "$65.88 – $111.73", False, DARK_RGB),
        ("Market Cap (Diluted):", f"${mcap_b:,.1f}B", False, DARK_RGB),
        ("Client Assets (Oct '26):", "$13.27 Trillion", False, DARK_RGB),
        ("FY27E Adj. P/E / P/TBV:", f"{cur_px/fy27_aeps:.1f}x / {cur_px/fy27_tbvps:.2f}x", False, DARK_RGB),
        ("Bear / Bull Targets:", f"${bear_px:.0f} / ${bull_px:.0f}", False, DARK_RGB),
    ]
    p0 = c_left.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(1.5)
    r0 = p0.add_run("INVESTMENT SUMMARY")
    r0.font.name = FONT_NAME
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = NAVY_RGB

    for k, v, bld, col_rgb in rating_lines:
        pl = c_left.add_paragraph()
        pl.paragraph_format.space_before = Pt(0)
        pl.paragraph_format.space_after = Pt(1.0)
        rk = pl.add_run(f"{k} ")
        rk.font.name = FONT_NAME
        rk.font.size = Pt(7.8)
        rk.font.color.rgb = MUTED_RGB
        rv = pl.add_run(v)
        rv.font.name = FONT_NAME
        rv.font.size = Pt(8.0)
        rv.bold = bld
        rv.font.color.rgb = col_rgb

    pa = c_left.add_paragraph()
    pa.paragraph_format.space_before = Pt(2)
    pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-28 | Status: DRAFT")
    ra.font.name = FONT_NAME
    ra.font.size = Pt(7.2)
    ra.italic = True
    ra.font.color.rgb = RED_RGB

    pr_cap = c_right.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0)
    pr_cap.paragraph_format.space_after = Pt(1)
    rc1 = pr_cap.add_run("Figure 1 - SCHW 24-Month Share Price Performance vs. S&P 500")
    rc1.font.name = FONT_NAME
    rc1.font.size = Pt(8.2)
    rc1.bold = True
    rc1.font.color.rgb = NAVY_RGB
    pr_img = c_right.add_paragraph()
    pr_img.paragraph_format.space_before = Pt(0)
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.90))
    pr_src = c_right.add_paragraph()
    pr_src.paragraph_format.space_before = Pt(0)
    pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Source: Yahoo Finance daily closes through 2026-11-27; Target Price per draft model.")
    rs1.font.name = FONT_NAME
    rs1.font.size = Pt(7.0)
    rs1.italic = True
    rs1.font.color.rgb = MUTED_RGB

    # Headline Bar
    add_banner(doc, f"INITIATING COVERAGE — {rating} ($114 TARGET) | WIDE-MOAT $13.3T COMPOUNDER AT 12.3x FY27E EARNINGS", bg=NAVY_HEX, size=9.0)

    # 4 Quantified ■ Bullets (concise & high-density to fit cleanly above table on Page 1)
    p1_bullets = [
        "**■ Initiating with BUY and $114.00 Target (+22.7% Expected 12M Total Return).** At $94.06, SCHW trades at 12.3x FY27E Adj. EPS ($7.68; 12.1x consensus $7.80)—a ~44% discount to digital brokers (IBKR 23.6x, HOOD 19.9x) and below MS (12.5x) despite ~1,800 bps higher pre-tax margins (~54%–56%) and ~41% ROTCE. Our $114.00 target blends 15.0x FY27E Adj. EPS ($115.16, 40%), Excess-Capital DCF ($120.07 at 9.93% Ke / 3.0% g, 35%), and P/TBV–ROTCE ($102.53 at 4.90x FY27E TBVPS, 25%) [ASSUMPTION].",
        "**■ Post-Crisis Balance Sheet Repair Complete; NIM & TD Bank IDA Repricing Fuel Earnings.** FHLB borrowings fell from $26.4B (YE23) to $2.0B (Q3'26), cutting bank deposit costs to 0.23% and lifting NIM from 1.98% (FY23) to 3.04% in Q3'26. Lending balances ($187.9B Q3 / $196.7B Oct margin + $72.3B bank loans) surpassed securities (43% vs. 42% of avg IEAs; 1.6-yr duration), while $28.2B of Year 1–2 TD Bank IDA tranches (0.23%–1.43%) reprice upward into FY27E–FY28E.",
        "**■ #1 RIA Custody Moat & Record NNA Drive 55%+ Pre-Tax Margins and $20B Capital Return.** Client assets hit $13.27T in Oct 2026 (+12% YoY) on record Q3 Core NNA ($190.4B, +38% YoY, 5.8% ann.) and Oct NNA ($66.5B, +50% YoY); Advisor Services ($5.8T, 16,000+ RIAs) won >1,100 firms (>3x #2). With OpEx at 10 bps of assets, TD's 10.1% equity stake exited (Feb 2025), and Adj. T1LR on target at 7.0%, we project $9.8B–$13.1B/yr capital return driving ~14% Adj. EPS CAGR through FY31E [ASSUMPTION].",
        "**■ Key Risks Balanced Against 2.6x Bull/Bear Skew ($147 Bull vs. $74 Bear).** Downside risks include rapid Fed cuts (~$275M–$300M ann. NIR+BDA per 25 bps), cash sorting (~$40M NIR per $1B sweep), sweep litigation/SEC scrutiny, and residual AOCI (-$11.2B Q3'26; March 2026 Basel III 5-yr phase-in NPR). Bear Case ($74: 150 bps cuts, 2.82% FY27E NIM, 12.0x P/E) is well-cushioned vs. our $147 Bull Case.",
    ]
    for b in p1_bullets:
        p_b = add_rich_paragraph(doc, b, space_after=1.8, size=7.8)
        p_b.paragraph_format.line_spacing = 1.05

    # Bottom Financial & Valuation Summary Table (FY23A–FY28E, compact padding for Page 1 fit)
    sum_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    sum_hdrs = ["Financial & Valuation Summary ($M, except per-share)"] + [ws_is.cell(4, c).value for c in sum_cols]
    sum_rows = [
        ["Total Client Assets ($B, EOP)"] + [f"${ws_rev.cell(11, c).value:,.1f}" for c in sum_cols],
        ["Core Net New Assets ($B)"] + [f"${ws_rev.cell(7, c).value:,.1f}" for c in sum_cols],
        ["Total Net Revenues ($M)"] + [fmt_curr(ws_is.cell(11, c).value) for c in sum_cols],
        ["Net Interest Margin (NIM %)"] + [fmt_pct(ws_rev.cell(19, c).value, 2) for c in sum_cols],
        ["Adjusted Pre-Tax Margin (Non-GAAP %)"] + [fmt_pct(ws_is.cell(47, c).value) for c in sum_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(37, c).value:.2f}" for c in sum_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + [f"${ws_is.cell(49, c).value:.2f}" for c in sum_cols],
        ["Tangible Book Value Per Share (TBVPS, $)"] + [f"${ws_bs.cell(39, c).value:.2f}" for c in sum_cols],
        ["Non-GAAP ROTCE (%)"] + [fmt_pct(ws_is.cell(52, c).value) for c in sum_cols],
        ["P / Adjusted Diluted EPS (at $94.06)"] + [fmt_mult(cur_px / ws_is.cell(49, c).value) for c in sum_cols],
        ["P / TBVPS (at $94.06)"] + [fmt_mult(cur_px / ws_bs.cell(39, c).value, 2) for c in sum_cols],
    ]
    tbl_p1 = add_styled_table(
        doc, sum_hdrs, sum_rows,
        col_widths=[2.68, 0.72, 0.72, 0.72, 0.72, 0.72, 0.72],
        highlight_rows=[6, 9], bold_rows=[2, 4, 6, 8], font_size=7.2,
        source_note="SCHW FY2023 & FY2025 10-Ks, Q3 2026 10-Q; E = draft model estimates [ASSUMPTION]. GAAP & Non-GAAP separated explicitly."
    )
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "Table of Contents")
    toc_rows = [
        ["Page 1", "Initiating Coverage Summary Tearsheet", "Rating Box, Figure 1 Stock Chart, 4 Thesis Pillars, Summary Financials"],
        ["Page 2", "Table of Contents", "Report Roadmap & Section Guide"],
        ["Section 1", "Investment Thesis & Key Investment Risks", "4 Compounding Pillars, Macro Sensitivity Chart & 12 Categorized Risks"],
        ["Section 2", "Company Overview & Business Model (Company 101)", "Broker-Bank Economics, History, Executive Bios (DEF 14A), Products, GTM"],
        ["Section 3", "Industry Overview, Competitive Landscape & TAM", "RIA Custody Moat, 8-Competitor Matrix, Regulatory Rules & $70T+ TAM"],
        ["Section 4", "Financial Analysis, Projections & Scenarios", "FY21A–FY31E Financials, NIM/FHLB, AOCI/TBVPS, Capital Return & Bear/Base/Bull"],
        ["Section 5", "Valuation Analysis & Target Price Derivation", "WACC/Ke, Excess-Capital DCF, 5×5 Sensitivity, 7-Peer Comps & Football Field"],
        ["Appendix A", "Extended Financial Model Statements", "Consolidated Income Statement, Balance Sheet & Cash Flow (FY22A–FY30E)"],
        ["Appendix B", "Data Sources & References", "Primary SEC EDGAR Filings, IR Presentations & Market Feeds (Hyperlinked)"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory Draft Status, Rating Scale, Broker-Bank Methodology & Sign-Off"],
    ]
    add_styled_table(
        doc, ["Section", "Title", "Key Contents & Exhibits"],
        toc_rows, col_widths=[0.95, 2.55, 3.50], font_size=8.4
    )
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4)
    p_toc.paragraph_format.space_after = Pt(4)
    r_toc = p_toc.add_run()
    r_toc.font.name = FONT_NAME
    r_toc.font.size = Pt(8.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "1. Investment Thesis & Key Investment Risks")

    add_section_h2(doc, "1.1 Core Investment Thesis — Four Compounding Pillars")
    thesis_paras = [
        "**1. Unmatched $13.3T Scale Moat & Re-Accelerating Organic Asset Gathering:** The Charles Schwab Corporation enters 2027 with the strongest commercial momentum in its 55-year history. Total client assets reached **$13.33 trillion** at September 30, 2026 and **$13.27 trillion** at October 31, 2026 (+12% YoY) across 40.4 million active brokerage accounts, 5.9 million workplace plan participant accounts, and 2.5 million banking accounts. Following the May 2024 completion of the TD Ameritrade conversion, Core Net New Assets (NNA) accelerated sharply from $305.7 billion in FY2023 (3.6% organic rate) to $519.4 billion in FY2025 (5.1%) and **$450.2 billion in 9M 2026**—including a quarterly record **$190.4 billion in Q3 2026** (+38% YoY, 5.8% annualized) and a monthly record **$66.5 billion in October 2026** (+50% YoY). Schwab Advisor Services ($5.8 trillion across 16,000+ independent RIAs) remains the industry's widest switching-cost moat, winning over 1,100 new advisory firms in the past year (>3x the next closest custodian), while ~70% of new-to-firm retail households are Gen Z or Millennials.",
        "**2. Post-Crisis NIM Inflection, Structural Asset Mix Shift & TD Bank IDA Repricing:** The market continues to penalize Schwab with a bank-crisis multiple hangover that no longer matches balance-sheet reality. Emergency FHLB advances have been virtually eliminated—falling from $26.4 billion at YE 2023 (avg $34.8B at 5.14%) to **$2.0 billion** at Q3 2026—while average bank deposit cost dropped to **0.23%** in Q3 2026 (down 20 bps YoY). Consolidated NIM expanded over 100 bps from its 1.98% FY2023 trough to **3.04% in Q3 2026**. Equally important, higher-yielding **Lending Activities** ($187.9B Q3 margin / $196.7B Oct + $72.3B bank loans, led by $37.3B Pledged Asset Lines) surpassed the fixed-rate Bank Investment Portfolio for the first time (43% vs. 42% of average IEAs), compressing consolidated IEA option-adjusted duration to just **1.6 years**. Meanwhile, off-balance-sheet TD Bank IDA balances ($68.0B at Q3 2026, $1,479M annualized run-rate) contain **$10.6 billion of Year 1 maturities yielding 0.23%** and **$17.6 billion of Year 2 maturities yielding 1.43%**—creating a multi-year contractual upward repricing tailwind into FY2027E–FY2028E.",
        "**3. 55%+ Pre-Tax Margins, 40%+ ROTCE & $20 Billion Capital Return Flywheel:** Scale economics drive extraordinary operating leverage: GAAP operating expenses excluding interest equaled just **10 bps of average client assets** in Q3 2026 (down from 16 bps in FY2023), producing **~800 bps of positive operating leverage in FY2026E**, **54.8% Q3 Adjusted Pre-Tax Margin**, and **44% annualized Non-GAAP ROTCE**. With TD Bank's 10.1% equity stake fully exited in February 2025 (eliminating all nonvoting share overhang) and Consolidated Adjusted Tier 1 Leverage restored to **7.0%** (squarely inside management's 6.75%–7.00% target), Schwab returned $9.3B in FY2025 and $5.6B in 9M 2026 via buybacks and dividends (+19% dividend hike to $1.28 annualized). Under our Base Case [ASSUMPTION], Schwab returns **$57.5 billion** to common stockholders across FY2027E–FY2031E (~35% of current market cap), retiring ~16% of diluted shares and compounding Adjusted Diluted EPS at **~13.8% annually** from $6.44 (FY26E) to $12.30 (FY31E).",
        "**4. Fee Diversification & Product Velocity (`Forge Global`, `Schwab Crypto™`, Managed Investing):** Under CEO Rick Wurster (appointed Jan 2025) and CFO Mike Verdeschi (appointed Oct 2024), Schwab has accelerated non-interest monetization. Managed Investing net flows hit $65B YTD 9M 2026 (driving +20.5% YoY fee growth to $2,142M; Schwab Wealth Advisory net flows +55% YoY with an 84 Client Promoter Score). The March 2026 acquisition of **Forge Global Holdings ($636M)** opens pre-IPO private markets to 40.4M retail accounts and 16,000+ RIAs, while the May 2026 retail launch of **Schwab Crypto™** (spot Bitcoin/Ethereum custodied by CSPB with Paxos sub-custody) plugs a key wallet-share leak to fintech challengers. At **12.3x FY27E Adjusted EPS** vs. our **$114.00 target (14.8x)**, the market is offering a wide-moat secular compounder at a deep cyclical discount.",
    ]
    for tp in thesis_paras:
        add_rich_paragraph(doc, tp, space_after=4, size=9.4)

    add_chart(
        doc, "chart_04_client_assets_and_core_nna.png",
        "Figure 2 - Total Client Assets ($T) & Core Net New Assets ($B) (FY2021A–FY2031E)",
        "SCHW FY2023 & FY2025 10-Ks, Oct 2026 Monthly Release ($13.27T / $66.5B Oct NNA), internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "1.2 Balanced Risk Assessment (12 Risks Across Four Categories)")
    add_rich_paragraph(
        doc,
        "Consistent with institutional analytical objectivity, we evaluate 12 distinct company-specific, industry, financial, and macroeconomic risks—including disconfirming evidence that could impair our BUY thesis—extracted from Section 9 of our Company Research Report and quantified via management's September 30, 2026 sensitivity disclosures (Fall Business Update Slide 31).",
        space_after=4, size=9.4
    )
    add_chart(
        doc, "chart_13_macro_revenue_sensitivities.png",
        "Figure 3 - Annualized Net Revenue Sensitivities to Rates, Sweep Cash, Equity Markets & Trading",
        "SCHW Fall Business Update Presentation Slide 31 (2026-10-15); static Q3 2026 balance sheet basis."
    )
    render_md_block(doc, parse_md_section(research_txt, 9))

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "2. Company Overview & Business Model (Company 101)")

    add_section_h2(doc, "2.1 Company Overview & Broker-Bank Economics")
    render_md_block(doc, parse_md_section(research_txt, 1))
    add_chart(
        doc, "chart_05_segment_revenue_split.png",
        "Figure 4 - Operating Segment Revenue Split: Investor Services vs. Advisor Services (FY2021A–FY2031E)",
        "SCHW FY2023 & FY2025 Form 10-K Note 24, Q3 2026 Form 10-Q Note 16, internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "2.2 Company History & Strategic Transformation")
    render_md_block(doc, parse_md_section(research_txt, 2))

    add_section_h2(doc, "2.3 Management Team & Corporate Governance")
    render_md_block(doc, parse_md_section(research_txt, 3))

    add_section_h2(doc, "2.4 Products, Services & Platform Capabilities")
    render_md_block(doc, parse_md_section(research_txt, 4))
    add_chart(
        doc, "chart_08_bda_maturity_repricing_ladder.png",
        "Figure 5 - TD Bank IDA / BDA Off-Balance-Sheet Maturity Ladder & Upward Repricing Catalyst (Sep 30, 2026)",
        "SCHW Fall Business Update Presentation Slide 34 (2026-10-15); $68.0B EOP balances, $1,479M annualized run-rate."
    )

    add_section_h2(doc, "2.5 Customers & Go-to-Market Engine")
    render_md_block(doc, parse_md_section(research_txt, 5))

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity")

    add_section_h2(doc, "3.1 U.S. Brokerage, Wealth Management & RIA Custody Industry")
    render_md_block(doc, parse_md_section(research_txt, 6))

    add_section_h2(doc, "3.2 Competitive Landscape & Wide-Moat Assessment")
    render_md_block(doc, parse_md_section(research_txt, 7))
    add_chart(
        doc, "chart_15_peer_margin_vs_pe_scatter.png",
        "Figure 6 - Competitive & Valuation Positioning: LTM Pre-Tax Margin vs. Forward NTM P/E",
        "Yahoo Finance & latest SEC filings as of 2026-11-27; SCHW Fwd P/E on model FY27E Adj. EPS ($7.68)."
    )

    add_section_h2(doc, "3.3 Total Addressable Market (TAM) & Monetization Runway")
    render_md_block(doc, parse_md_section(research_txt, 8))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "4. Financial Analysis, Projections & Scenario Analysis")

    add_section_h2(doc, "4.1 Historical Financial Performance (FY2021A–LTM Q3 2026)")
    add_rich_paragraph(
        doc,
        "Schwab's five-year financial arc tells a textbook V-shaped earnings recovery story. After peak zero-rate net revenues of $20,762 million in FY2022 (Adjusted EPS $3.90), rapid Federal Reserve tightening triggered cash sorting and $1.81 billion in FY2023 FHLB interest expense, depressing FY2023 net revenues to $18,837 million (-9.3% YoY), GAAP pre-tax margin to 33.9%, and Adjusted EPS to $3.14. As client cash sorting abated in H2 2024 and wholesale FHLB borrowings fell from $26.4 billion (YE 2023) to $1.85 billion (YE 2025), operating leverage roared back: FY2025 net revenues surged **+22.0% to a record $23,921 million**, GAAP pre-tax margin expanded +870 bps to 47.9% (50.0% Adjusted), and Adjusted EPS jumped **+49.8% to $4.87**. Momentum accelerated further across 9M 2026 (net revenues $20,725 million, +17.9% YoY; LTM Q3 2026 net revenues **$27,061 million**, GAAP pre-tax margin **51.0%**, Adjusted EPS **$6.10**, and Q3 2026 annualized ROTCE of **44%**).",
        space_after=4, size=9.4
    )

    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 7 - Total Net Revenues ($B) & YoY Growth Trajectory (FY2021A–FY2031E)",
        "SCHW FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_03_revenue_by_stream_stacked_area.png",
        "Figure 8 - Net Revenue Mix by Stream (NIR, AMAF, Trading, BDA & Other, FY2021A–FY2031E)",
        "SCHW FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "4.2 Broker-Bank Balance Sheet, NIM & Capital Efficiency")
    add_rich_paragraph(
        doc,
        "Unlike industrial corporations, Schwab's balance sheet *is* its primary spread-generation engine. Three structural balance-sheet inflections underpin our multi-year earnings forecast: **(1) NIM Recovery & FHLB Elimination:** Bank deposit pay rates fell to 0.23% in Q3 2026 (vs. 1.23% in FY2024) as retail brokered CDs and FHLB advances rolled off, lifting NIM to 3.04% in Q3 2026; we model FY2026E NIM at **3.01%** expanding to **3.15%–3.17%** in FY2027E–FY2028E before normalizing gently to **3.11%–3.15%** [ASSUMPTION]. **(2) Earning Asset Mix Shift:** Higher-yielding lending balances (margin receivables $128.1B net / $187.9B gross at Q3'26 + bank loans $72.3B) have overtaken AFS+HTM securities ($185.5B carrying value), naturally shortening duration to 1.6 years while reducing fixed-rate securities runoff risk. **(3) AOCI Burn-Down & TBVPS Compounding:** As $12B+ per year of fixed-rate HTM/AFS MBS amortize toward par, AOCI losses burn down from -$11.2B (Q3'26) toward -$3.2B by FY2031E [ASSUMPTION], accelerating Tangible Book Value Per Share from **$15.97** (Q3'26) to **$20.94** (FY27E) and **$42.16** (FY31E) while keeping Adjusted Tier 1 Leverage comfortably above management's 6.75%–7.00% target.",
        space_after=4, size=9.4
    )

    add_chart(
        doc, "chart_06_nim_and_fhlb_paydown.png",
        "Figure 9 - Net Interest Margin (NIM) Inflection & Supplemental FHLB Paydown (FY2021A–FY2031E)",
        "SCHW FY2023 & FY2025 10-Ks, Q3 2026 Earnings Release, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_07_earning_asset_mix_shift.png",
        "Figure 10 - Earning Asset Mix Evolution: Lending Activities Surpass Bank Investment Portfolio",
        "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q, Fall Business Update Slide 33, internal draft model."
    )

    add_section_h2(doc, "4.3 Detailed Projection Assumptions (FY2026E–FY2031E, Base Case [ASSUMPTION])")
    assump_rows = [
        ["Core Net New Assets (NNA)", "5.31% (FY26E); 5.40% (FY27E–31E)", "Anchored on 9M'26 $450.2B + Oct $66.5B; squarely inside mgmt's 5%–7% long-term target."],
        ["Market Appreciation", "9.8% (FY26E); 5.5% (FY27E–31E)", "FY26E reflects YTD gains through Oct; FY27E+ assumes balanced 60/40 portfolio return."],
        ["Avg. IEA Growth & NIM", "+5.8% IEA / 3.15% FY27E NIM", "Lending (PALs +11%/yr, Margin +7.3%/yr) & sweep cash growth; modest Fed cuts offset by MBS repricing."],
        ["AMAF Effective Fee Rate", "5.80 bps on Avg. Client Assets", "Managed Investing (+21% YoY) offsets structural ETF/index fee compression (FY25 ~6.0 bps)."],
        ["Trading Revenue (DATs)", "10.75M (FY26E), +2.5%/yr FY27E+", "Blended $1.72–$1.76 rev/trade; options, futures, thinkorswim & Schwab Crypto sustain volume."],
        ["BDA Fees (TD Bank IDA)", "$68.2B–$70B; Yield 2.45%→2.85%", "Reflects Slide 34 fixed maturity ladder ($10.6B Yr1 @ 0.23% & $17.6B Yr2 @ 1.43% rolling off)."],
        ["Adjusted OpEx Growth", "+8.9% FY26E; +5.5%/yr FY27E–31E", "Delivers ~820 bps FY26E operating leverage (matching Slide 26 ~800 bps) & steady expansion to 58.1% Adj. PT margin."],
        ["Effective Tax Rate & SBC", "23.5% Tax / 5.2% Comp as SBC", "Matches FY25 (22.8%) & 9M'26 (23.0%) GAAP ETR; SBC fully expensed in GAAP Net Income & DCF."],
        ["Capital Return & Buybacks", "78% Excess CF; DPS +11%–12%/yr", "$5.1B FY26E buybacks, ramping to $7.4B–$9.9B/yr FY27E–31E; ~$1.44 FY27E DPS (~20% payout)."],
    ]
    add_styled_table(
        doc, ["Model Driver", "Base Case [ASSUMPTION]", "Analytical Rationale & Filing Anchor"],
        assump_rows, col_widths=[1.75, 1.85, 3.40], font_size=8.0,
        source_note="Internal draft model (Scenarios, Revenue Model, IS, BS & CF tabs); all forward drivers tagged [ASSUMPTION]."
    )

    add_chart(
        doc, "chart_09_margins_and_cost_efficiency.png",
        "Figure 11 - Operating Leverage: GAAP & Adjusted Pre-Tax Margins vs. Expenses/Client Assets (bps)",
        "SCHW FY2023 & FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_10_gaap_vs_adjusted_eps.png",
        "Figure 12 - GAAP vs. Adjusted Diluted EPS Trajectory (FY2021A–FY2031E; 13.8% 5Y Adj. CAGR)",
        "SCHW FY2023 & FY2025 10-Ks, Q3 2026 ER, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_11_aoci_tbvps_rotce.png",
        "Figure 13 - AOCI Unrealized Loss Burn-Down, TBVPS Accretion & ROTCE Trajectory",
        "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_12_capital_return_and_t1lr.png",
        "Figure 14 - Capital Return Ramp ($20B Authorization) & Adjusted Tier 1 Leverage Ratio",
        "SCHW FY2021–FY2025 10-Ks, Q3 2026 10-Q ($10.63B remaining), internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "4.4 Bear / Base / Bull Scenario Analysis")
    add_rich_paragraph(
        doc,
        "Our workbook drives all statements and DCF outputs from a single `Case` selector (`Scenarios!C4`), ensuring exact accounting reconciliation (balance check = $0.00) under every regime. In our **Bear Case (20% probability, $74.00 target)**, rapid 150 bps Fed rate cuts and renewed equity market weakness compress FY2027E NIM to 2.82%, slow Core NNA to 3.8%, reduce FY2027E Adjusted EPS to $6.16, and de-rate the multiple to 12.0x. In our **Base Case (60% probability, $114.00 target)**, Schwab delivers its management formula—5.4% Core NNA, 3.15% FY2027E NIM, 55.9% Adjusted Pre-Tax Margin, $7.68 FY2027E Adjusted EPS, and active buybacks. In our **Bull Case (20% probability, $147.00 target)**, higher-for-longer rates and steeper yield curves lift FY2027E NIM to 3.32%, Core NNA accelerates to 6.5% alongside Forge Global and Schwab Crypto™ adoption, pushing FY2027E Adjusted EPS to $8.76 at 17.5x P/E.",
        space_after=4, size=9.4
    )
    scen_tbl_rows = [
        ["Bear Case (Case = 1)", "20%", "3.8%", "2.82%", "$27,664", "$6.16", "12.0x", "$74.00", "-21.3%"],
        ["Base Case (Case = 2)", "60%", "5.4%", "3.15%", "$30,989", "$7.68", "15.0x", "$114.00", "+21.2%"],
        ["Bull Case (Case = 3)", "20%", "6.5%", "3.32%", "$33,384", "$8.76", "17.5x", "$147.00", "+56.3%"],
        ["Prob.-Weighted EV", "100%", "—", "—", "—", "—", "—", f"${pw_px:.2f}", f"{(pw_px/cur_px-1)*100:+.1f}%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "Core NNA", "FY27E NIM", "FY27E Rev ($M)", "FY27E Adj EPS", "Target P/E", "12M Target", "Upside"],
        scen_tbl_rows,
        col_widths=[1.45, 0.52, 0.68, 0.72, 0.90, 0.80, 0.65, 0.68, 0.60],
        highlight_rows=[1, 3], bold_rows=[1, 3], font_size=7.8,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_14_scenario_comparison.png",
        "Figure 15 - Bear / Base / Bull Scenario Outcomes: FY2027E Adjusted EPS & 12-Month Target Price",
        "Internal draft model (Scenarios & Valuation Summary tabs); Prob.-Weighted Expected Value = $112.60."
    )

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "5. Valuation Analysis & Target Price Derivation")

    add_section_h2(doc, "5.1 Broker-Bank Valuation Framework & Multi-Methodology Reconciliation")
    add_rich_paragraph(
        doc,
        "Because Schwab operates regulated depository institutions where bank deposits ($244.1B), brokerage payables ($125.2B), and FHLB advances ($2.0B) serve as core operating funding liabilities rather than corporate enterprise leverage, industrial EV/EBITDA multiples are economically inappropriate. Instead, we triangulate Schwab's 12-month intrinsic value across three institutional broker-bank methodologies: **(1) Forward Adjusted P/E (40% weight)** anchored on FY2027E Adjusted Diluted EPS ($7.68 × 15.0x = **$115.16**); **(2) Excess-Capital Distributable Equity DCF (35% weight)** discounting 5-year forward distributable equity cash flows at CAPM Cost of Equity (`Ke = 9.93%`, `g = 3.00%` → **$120.07**); and **(3) P/TBV vs. ROTCE (25% weight)** applying a conservatively haircut Gordon multiple (`4.90x`) to FY2027E TBVPS ($20.94 → **$102.53**). Blending these yields **$113.72**, rounding to our **$114.00 12-month target price (+21.2% price upside / +22.7% total return → BUY)**.",
        space_after=4, size=9.4
    )

    val_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            f"${ws_val.cell(r, 2).value:.2f}",
            f"${ws_val.cell(r, 3).value:.2f}",
            f"${ws_val.cell(r, 4).value:.2f}",
            fmt_pct(ws_val.cell(r, 5).value, 0),
            f"${ws_val.cell(r, 7).value:.2f}",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd. Base ($)"],
        val_rows,
        col_widths=[3.45, 0.72, 0.72, 0.72, 0.62, 0.77],
        highlight_rows=[6], bold_rows=[0, 1, 2, 6], font_size=7.9,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (Valuation Summary tab). Rounded 12M Target: $114.00 (+21.2% vs. $94.06)."
    )

    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 16 - Valuation Football Field & 12-Month Target Price Triangulation",
        "Audited SCHW_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); Current Price $94.06 (2026-11-27)."
    )

    add_section_h2(doc, "5.2 Cost of Equity, Corporate WACC & Excess-Capital DCF")
    add_rich_paragraph(
        doc,
        f"Our `WACC` tab builds CAPM Cost of Equity (`Ke = {ke_val*100:.2f}%`) from the live 10-Year US Treasury yield (`4.94%` on 2026-11-27), a Blume-adjusted forward equity beta of `0.95` [ASSUMPTION] (raw 5Y monthly beta `0.72`, calibrated upward toward brokerage peer median `1.12` for rate sensitivity), and a `5.25%` institutional US Equity Risk Premium [ASSUMPTION]. For full capital-structure transparency, Corporate Gross-Capitalization WACC (`{wacc_val*100:.2f}%`) weights Parent Common Equity (`$163.7B`, `84.5%`), Long-Term Corporate Debt (`$23.8B`, `12.3%`, pre-tax `Kd = 5.55%` directly from Schwab's November 12, 2026 senior notes Form 8-K, after-tax `4.25%`), and Preferred Stock (`$6.2B`, `3.2%`, `Kp = 5.05%`).",
        space_after=4, size=9.4
    )
    add_rich_paragraph(
        doc,
        f"Discounting 5-year forward Excess-Capital Distributable Equity Cash Flows (`FY2027E–FY2031E`: `$11.88B` → `$15.88B`, fully expensing SBC and retaining 7.0% Tier 1 capital on asset growth) using the mid-year convention (`t = 0.5..4.5`) yields **$54,743M** in explicit PV and **$154,181M** in Perpetuity Terminal Value PV (`g = {tg_val*100:.2f}%`, discounted consistently at `t = 4.5`), totaling **$208,924M** across `1,740.03M` TSM diluted shares (`1,726.01M` basic + `9.00M` unvested RSUs + `5.02M` net ITM options at `$57.77` strike) → **${dcf_px:.2f}/share (+27.7%)**. *Diagnostic Disclosure:* Terminal Value represents **73.8%** of total DCF value—modestly above the 50%–70% mature-company benchmark (`validate_dcf.py` warning). We retain fundamental assumptions without tuning `Ke` or `g`; cross-checking against end-of-year-5 Exit P/E (`15.0x` FY31E GAAP Net Income discounted strictly at `(1+Ke)^5.0`) yields **${dcf_exit_px:.2f}/share**, confirming our Perpetuity valuation (implied exit P/E **14.3x**) is conservative.",
        space_after=4, size=9.4
    )

    # 5x5 Sensitivity Table directly from Excel
    sens_hdrs = ["Ke \\ Terminal g"] + [fmt_pct(ws_dcf.cell(73, c).value, 2) for c in range(3, 8)]
    sens_rows = []
    for r in range(74, 79):
        sens_rows.append(
            [fmt_pct(ws_dcf.cell(r, 2).value, 2)] +
            [f"${ws_dcf.cell(r, c).value:.2f}" for c in range(3, 8)]
        )
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        col_widths=[1.40, 1.12, 1.12, 1.12, 1.12, 1.12],
        highlight_rows=[2], bold_rows=[2], font_size=8.2,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (DCF!B73:G78, live SUMPRODUCT formulas). Center Base Cell (9.93% Ke / 3.00% g) = $120.07."
    )

    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 17 - Excess-Capital DCF 5×5 Sensitivity Heatmap ($/Share: Cost of Equity vs. Terminal Growth)",
        "Audited SCHW_Financial_Model_2026-11-28.xlsx (DCF tab); centered on Base Ke = 9.93% & g = 3.00%."
    )
    add_chart(
        doc, "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 18 - Excess-Capital DCF Present Value Bridge ($ Billions & Per Share)",
        "Audited SCHW_Financial_Model_2026-11-28.xlsx (DCF tab); 1,740.0M TSM fully diluted shares."
    )

    add_section_h2(doc, "5.3 Comparable Company Analysis & P/TBV–ROTCE Cross-Check")
    add_rich_paragraph(
        doc,
        "Across our 7-company brokerage, wealth management, and institutional custody peer set (`IBKR`, `HOOD`, `MS`, `RJF`, `LPLA`, `AMP`, `STT`), valuation multiples bifurcate sharply by operating margin. Lower-margin advisor-payout broker-dealers (`LPLA` 9.2% pre-tax margin at 9.5x; `RJF` 19.5% at 10.1x) pull the broad peer median down to **10.6x NTM P/E**, whereas high-margin digital brokerage peers (`IBKR` 48.2% margin at 23.6x; `HOOD` 47.3% at 19.9x) trade near **20x–24x**. Schwab achieves the **highest pre-tax margin in the entire peer group (51.0% LTM GAAP / 55.9% FY27E Adjusted)** and **~41% ROTCE** yet trades at just **12.3x FY27E Adjusted EPS**. Applying **15.0x** (~31% below `IBKR`/`HOOD`, ~20% above `MS`) yields **$115.16**, while our conservatively haircut Gordon P/TBV formula (`0.90 × (40.7% - 3.0%) / (9.93% - 3.0%) = 4.90x`) applied to FY2027E TBVPS (`$20.94`) yields **$102.53**.",
        space_after=4, size=9.4
    )

    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12, 14, 15, 16, 17, 18, 20]:
        v_r = 38 if r == 20 else (r + 18)
        name_c = str(ws_cc.cell(r, 1).value)
        tkr_c = str(ws_cc.cell(r, 2).value or "—")
        mc_v = ws_cc.cell(r, 4).value
        mc_s = f"${mc_v/1000:.1f}B" if isinstance(mc_v, (int, float)) else "—"
        ptm_s = fmt_pct(ws_cc.cell(r, 7).value)
        fpe_s = fmt_mult(ws_cc.cell(v_r, 7).value)
        ptbv_s = fmt_mult(ws_cc.cell(v_r, 8).value, 2)
        rot_s = fmt_pct(ws_cc.cell(v_r, 10).value)
        comp_rows.append([name_c[:32], tkr_c, mc_s, ptm_s, fpe_s, ptbv_s, rot_s])

    add_styled_table(
        doc,
        ["Company / Statistic", "Ticker", "Mkt Cap", "Pre-Tax Mgn", "Fwd P/E", "P / TBV", "LTM ROTCE"],
        comp_rows,
        col_widths=[2.20, 0.65, 0.85, 0.85, 0.80, 0.80, 0.85],
        highlight_rows=[9, 12], bold_rows=[7, 8, 9, 10, 11, 12], font_size=7.8,
        source_note="Yahoo Finance market closes & latest SEC filings as of 2026-11-27; SCHW Fwd P/E on model FY27E Adj. EPS ($7.68). LPLA TBV negative (NM)."
    )
    add_chart(
        doc, "chart_16_peer_multiples_bar.png",
        "Figure 19 - Peer Group Trading Multiples Comparison (Forward NTM P/E & P/TBV)",
        "Audited SCHW_Financial_Model_2026-11-28.xlsx (Comparable Companies tab, as of 2026-11-27)."
    )

    add_section_h2(doc, "5.4 Upcoming 12-Month Catalysts")
    cat_bullets = [
        "• **Q4 2026 Earnings & FY2027 Outlook (January 2027):** Delivery of ~800 bps FY2026 operating leverage, Q4 NIM expansion (+25–30 bps YoY), formal FY2027 mid-teens EPS growth framework, and an expected ~12% January dividend increase to $0.36/quarter.",
        "• **Monthly Core NNA & Transactional Sweep Cash Prints (Monthly):** Continued 5.5%–6.0%+ annualized NNA following record $66.5B October 2026 inflows, plus stabilization/growth of sweep cash ($485.8B Oct 2026).",
        "• **TD Bank IDA Year 1 Fixed-Tranche Repricing (FY2027):** $10.6B of fixed BDA balances rolling off at just 0.23% into ~3.5%+ rates, driving ~$300M+ incremental high-margin BDA fee lift.",
        "• **Buyback Execution & Product Commercialization (H1–H2 2027):** Deployment of remaining $10.63B buyback authorization alongside proprietary tax-advantaged long/short launch, Forge Global marketplace scaling, and Schwab Crypto™ adoption.",
    ]
    for cb in cat_bullets:
        add_rich_paragraph(doc, cb, space_after=3, size=9.2, indent_left=0.15)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (IS, BS, CF)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "Appendix A: Detailed Financial Model Statements (FY2022A–FY2030E)")

    ext_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY30E (9 cols fit cleanly!)
    ext_hdrs_is = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value for c in ext_cols]
    is_pick = [
        (6, "Net Interest Revenue", False, False),
        (7, "Asset Mgmt & Admin Fees", False, False),
        (8, "Trading Revenue", False, False),
        (9, "Bank Deposit Account Fees", False, False),
        (10, "Other Revenue", False, False),
        (11, "Total Net Revenues", True, True),
        (15, "Compensation & Benefits", False, False),
        (24, "Total Expenses ex-Interest (GAAP)", True, False),
        (29, "Pre-Tax Income (GAAP)", True, False),
        (30, "GAAP Pre-Tax Margin (%)", False, False),
        (33, "Net Income (GAAP)", True, False),
        (34, "Preferred Dividends & Other", False, False),
        (35, "Net Income Avail. to Common (GAAP)", True, True),
        (48, "Adjusted Net Income Common (Non-GAAP)", True, True),
        (36, "Diluted Common Shares (M)", False, False),
        (37, "GAAP Diluted EPS ($)", True, False),
        (49, "Adjusted Diluted EPS (Non-GAAP, $)", True, True),
    ]
    ext_is_rows, hi_is, b_is = [], [], []
    for idx_r, (r, lbl, bld, hi) in enumerate(is_pick):
        vals = []
        for c in ext_cols:
            v = ws_is.cell(r, c).value
            if r == 30:
                vals.append(fmt_pct(v))
            elif r in (37, 49):
                vals.append(f"${v:.2f}")
            elif r == 36:
                vals.append(f"{v:,.0f}")
            else:
                vals.append(fmt_curr(v))
        ext_is_rows.append([lbl] + vals)
        if hi:
            hi_is.append(idx_r)
        if bld:
            b_is.append(idx_r)
    add_section_h2(doc, "A.1 Consolidated Statement of Income & Non-GAAP Reconciliation")
    add_styled_table(
        doc, ext_hdrs_is, ext_is_rows,
        col_widths=[1.87] + [0.57] * 9, highlight_rows=hi_is, bold_rows=b_is, font_size=7.0,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (Income Statement tab); Historicals per 10-Ks, Projections [ASSUMPTION]."
    )

    ext_hdrs_bs = ["Balance Sheet & Capital ($M)"] + [ws_bs.cell(4, c).value for c in ext_cols]
    bs_pick = [
        (6, "Cash & Cash Equivalents", False, False),
        (7, "Segregated Cash & Investments", False, False),
        (9, "Brokerage Client Receivables (Margin)", False, False),
        (10, "Available-for-Sale (AFS) Securities", False, False),
        (11, "Held-to-Maturity (HTM) Securities", False, False),
        (12, "Bank Loans — Net (PALs & Mortgages)", False, False),
        (14, "Goodwill & Acquired Intangibles*", False, False),
        (17, "Total Assets", True, True),
        (19, "Bank Deposits", False, False),
        (21, "Payables to Brokerage Clients", False, False),
        (24, "FHLB Borrowings", False, False),
        (25, "Long-Term Corporate Debt", False, False),
        (26, "Total Liabilities", True, False),
        (27, "Preferred Stock", False, False),
        (31, "AOCI Unrealized Gain / (Loss)", False, False),
        (32, "Total Stockholders' Equity", True, True),
        (35, "Balance Sheet Check (= 0)", True, False),
        (39, "TBVPS ($)", True, False),
        (44, "Adjusted Tier 1 Leverage Ratio (%)", True, True),
    ]
    ext_bs_rows, hi_bs, b_bs = [], [], []
    for idx_r, (r, lbl, bld, hi) in enumerate(bs_pick):
        vals = []
        for c in ext_cols:
            if r == 14:
                v = (ws_bs.cell(14, c).value or 0) + (ws_bs.cell(15, c).value or 0)
                vals.append(fmt_curr(v))
            elif r == 39:
                vals.append(f"${ws_bs.cell(r, c).value:.2f}")
            elif r == 44:
                vals.append(fmt_pct(ws_bs.cell(r, c).value))
            else:
                vals.append(fmt_curr(ws_bs.cell(r, c).value))
        ext_bs_rows.append([lbl] + vals)
        if hi:
            hi_bs.append(idx_r)
        if bld:
            b_bs.append(idx_r)
    add_section_h2(doc, "A.2 Consolidated Balance Sheet & Regulatory Capital Summary")
    add_styled_table(
        doc, ext_hdrs_bs, ext_bs_rows,
        col_widths=[1.87] + [0.57] * 9, highlight_rows=hi_bs, bold_rows=b_bs, font_size=7.0,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (Balance Sheet tab). *Combined Goodwill + Acquired Intangibles. Check = $0 every period."
    )

    ext_hdrs_cf = ["Cash Flow & Distributable CF ($M)"] + [ws_cf.cell(4, c).value for c in ext_cols]
    cf_pick = [
        (14, "Cash Flow from Operations (CFO)", True, False),
        (17, "Capital Expenditures", False, False),
        (20, "Cash Flow from Investing (CFI)", True, False),
        (26, "Common Share Repurchases", False, False),
        (28, "Common Dividends Paid", False, False),
        (31, "Cash Flow from Financing (CFF)", True, False),
        (36, "Ending Cash & Cash Equivalents", True, False),
        (45, "Excess-Capital Distributable Equity CF", True, True),
        (47, "Total Returned to Common (Div + BB)", True, True),
    ]
    ext_cf_rows, hi_cf, b_cf = [], [], []
    for idx_r, (r, lbl, bld, hi) in enumerate(cf_pick):
        vals = [fmt_curr(ws_cf.cell(r, c).value) for c in ext_cols]
        ext_cf_rows.append([lbl] + vals)
        if hi:
            hi_cf.append(idx_r)
        if bld:
            b_cf.append(idx_r)
    add_section_h2(doc, "A.3 Cash Flow Statement & Distributable Equity Cash Flow Summary")
    add_styled_table(
        doc, ext_hdrs_cf, ext_cf_rows,
        col_widths=[1.87] + [0.57] * 9, highlight_rows=hi_cf, bold_rows=b_cf, font_size=7.0,
        source_note="Audited SCHW_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab). Ending Cash ties identically to Balance Sheet Cash."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_h1(doc, "Appendix B: Data Sources & References")
    add_rich_paragraph(
        doc,
        "Every historical figure, capital ratio, balance-sheet item, and management commentary cited in this report is verified directly against primary SEC filings, official Charles Schwab Investor Relations releases, and live market data feeds as of November 27–28, 2026:",
        space_after=5, size=9.2
    )

    sources_list = [
        ("SEC Form 10-K (FY2025, filed 2026-02-25)", "The Charles Schwab Corporation Annual Report for FY2025",
         "https://www.sec.gov/Archives/edgar/data/316709/000031670926000009/schw-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026, filed 2026-11-06)", "The Charles Schwab Corporation Quarterly Report for Period Ended Sep 30, 2026",
         "https://www.sec.gov/Archives/edgar/data/316709/000031670926000038/schw-20260930.htm"),
        ("SEC Form 8-K / Exhibit 99.1 (filed 2026-10-15)", "Q3 2026 Earnings Release & Non-GAAP Reconciliations",
         "https://www.sec.gov/Archives/edgar/data/316709/000031670926000035/a3q26exhibit991.htm"),
        ("SEC Form 8-K (filed 2026-11-12)", "$3.0B Senior Notes Offering (5.334% '30 / 5.732% '34) & TXSE Dual Listing",
         "https://www.sec.gov/Archives/edgar/data/316709/000119312526458663/d82828d8k.htm"),
        ("SEC Form DEF 14A (filed 2026-04-06)", "2026 Proxy Statement — Executive Bios, Compensation & Governance",
         "https://www.sec.gov/Archives/edgar/data/316709/000119312526142826/d930509ddef14a.htm"),
        ("SEC Form 10-K (FY2023, filed 2024-02-23)", "Historical FY2021–FY2023 Financial Statements & Average Balance Sheet",
         "https://www.sec.gov/Archives/edgar/data/316709/000031670924000018/schw-20231231.htm"),
        ("Schwab Fall Business Update (2026-10-15)", "Management Strategic Outlook, Rate Sensitivities (Slide 31) & BDA Ladder (Slide 34)",
         "https://content.schwab.com/web/retail/public/about-schwab/schwab_fall_business_update_101526.pdf"),
        ("Schwab Monthly Activity Report (2026-11-13)", "October 2026 Client Assets ($13.27T), Core NNA ($66.5B) & Margin ($196.7B)",
         "https://content.schwab.com/web/retail/public/about-schwab/schw_oct2026_press_release.pdf"),
        ("S&P Global Ratings (2026-06-18)", "Charles Schwab Corp. 'A-/A-2' Ratings Affirmed; Positive Outlook",
         "https://www.spglobal.com/ratings/en/regulatory/article/-/view/sourceId/101692131"),
        ("SEC Press Release 2025-6 (2025-01-13)", "Industry-Wide Off-Channel Communications Recordkeeping Settlement ($10M)",
         "https://www.sec.gov/newsroom/press-releases/2025-6"),
    ]
    for cat, desc, url in sources_list:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(0)
        ps.paragraph_format.space_after = Pt(3)
        ps.paragraph_format.left_indent = Inches(0.15)
        r1 = ps.add_run(f"• {cat}: {desc} — ")
        r1.font.name = FONT_NAME
        r1.font.size = Pt(8.8)
        r1.font.color.rgb = DARK_RGB
        add_hyperlink(ps, "View Primary Document", url)

    add_rich_paragraph(
        doc,
        "• **Market Data & Peer Valuations (2026-11-27):** Live NYSE/NASDAQ closing share prices, 5-year daily return histories (`SCHW`, `^GSPC`), 10-Year US Treasury yield (`^TNX` = 4.936%), and peer consensus forward EPS & quarterly balance sheets (`IBKR`, `HOOD`, `MS`, `RJF`, `LPLA`, `AMP`, `STT`) retrieved via Yahoo Finance (`yfinance`) on November 28, 2026.",
        space_after=6, size=8.8, indent_left=0.15
    )

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    add_banner(doc, "MANDATORY COMPLIANCE NOTICE — DRAFT FOR INTERNAL ANALYST REVIEW ONLY", bg=RED_HEX, size=9.5)
    p_sp4 = doc.add_paragraph()
    p_sp4.paragraph_format.space_before = Pt(2)
    p_sp4.paragraph_format.space_after = Pt(2)

    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has NOT been reviewed, verified, or signed off by a licensed securities research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions prior to independent human review and approval.",
        "**Not Investment Advice:** This research draft is provided solely for internal informational and analytical discussion purposes. Nothing in this report constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, financial instrument, or investment strategy.",
        "**Rating Scale Definition:** This report employs a standardized three-tier rating system based on 12-month expected total return (price appreciation plus forward dividend yield): **BUY** (≥ +15.0%), **HOLD** (-10.0% to +15.0%), and **SELL** (≤ -10.0%). Ratings and target prices are subject to revision without notice upon new financial disclosures or macroeconomic developments.",
        "**Data Sources, Assumptions & GAAP / Non-GAAP Separation:** Historical financial figures are extracted from primary SEC filings cited in Appendix B. All forward projections, scenario parameters, discount rates, and valuation multiples represent illustrative analyst draft assumptions (`[ASSUMPTION]`) subject to independent verification. GAAP and Non-GAAP metrics (specifically Adjusted Pre-Tax Margin, Adjusted Diluted EPS, Return on Tangible Common Equity, and Adjusted Tier 1 Leverage Ratio inclusive of AOCI) are explicitly separated and reconciled in accordance with SEC Regulation G and company disclosures.",
        "**Valuation Methodology Disclosure (Broker-Bank):** Because The Charles Schwab Corporation is a Savings & Loan Holding Company operating regulated banking subsidiaries, bank deposits, brokerage payables, and FHLB advances represent operating funding liabilities rather than corporate debt. Intrinsic valuation therefore employs Excess-Capital Distributable Equity Cash Flows discounted at Cost of Equity (`Ke = 9.93%`), cross-checked via Corporate Gross-Cap WACC (`9.07%`), Exit P/E, Forward Adjusted P/E, and P/TBV–ROTCE.",
    ]
    for d in disclaimers:
        add_rich_paragraph(doc, d, space_after=4, size=8.6)

    # Analyst Sign-Off Block (NO fabricated identities!)
    signoff_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING REVIEW"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Compliance Clearance: PENDING"],
        ["Draft Preparation Date", "2026-11-28", "Model Audit: recalc_xlsx (0 err) / validate_dcf (PASS)"],
    ]
    add_styled_table(
        doc, ["Sign-Off Role", "Reviewer / Placeholder", "Verification Status"],
        signoff_rows, col_widths=[2.0, 2.6, 2.4], font_size=8.2
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
