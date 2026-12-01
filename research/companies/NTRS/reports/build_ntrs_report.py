#!/usr/bin/env python3
"""
Northern Trust Corporation (NASDAQ: NTRS) — Institutional Initiating Coverage Report Assembler (Task 5)
Programmatically builds NTRS_Initiation_Report_2026-11-30.docx via python-docx + openpyxl (data_only=True),
integrating Task 1 prose, Task 2/3 Excel tables, all 22 Task 4 charts (<= 6.0" width), clickable SEC hyperlinks,
and mandatory Disclosures & Important Disclaimers appendix. Zero raw markdown tokens left in DOCX.
"""

from __future__ import annotations

import json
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

REPO_ROOT = Path(__file__).resolve().parents[4]
NTRS_DIR = REPO_ROOT / "research" / "companies" / "NTRS"
DATA_DIR = NTRS_DIR / "data"
REPORTS_DIR = NTRS_DIR / "reports"
CHART_DIR = REPORTS_DIR / "charts"
MODEL_PATH = NTRS_DIR / "models" / "NTRS_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = REPORTS_DIR / "NTRS_Research_Document_2026-11-30.md"
VAL_MD_PATH = REPORTS_DIR / "NTRS_Valuation_Analysis_2026-11-30.md"
THESIS_MD_PATH = NTRS_DIR / "thesis.md"
OUT_DOCX = REPORTS_DIR / "NTRS_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
HDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
STRIPE_HEX = "F5F7FA"
WARN_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction: str) -> None:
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


def strip_md_tokens(text: str) -> str:
    """Ensure ZERO raw markdown syntax (**, *, `, #, links) leaks into Word paragraphs or table cells."""
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = text.replace("`", "").replace("**", "")
    text = re.sub(r"^\s*#{1,6}\s+", "", text)
    return text.strip()


def add_rich_paragraph(doc, text: str, font_size: float = 9.5, space_after: float = 4.5,
                       indent_in: float = 0.0, bullet_prefix: str | None = None, italic: bool = False):
    """Parse bold (**text**) cleanly into native Word runs with zero raw markdown characters remaining."""
    clean = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text).replace("`", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if indent_in > 0:
        p.paragraph_format.left_indent = Inches(indent_in)
    if bullet_prefix:
        r_b = p.add_run(bullet_prefix)
        r_b.bold = True
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(font_size)
        r_b.font.color.rgb = NAVY_RGB

    # Split on **bold** spans
    parts = re.split(r"(\*\*[^*]+\*\*)", clean)
    for part in parts:
        if not part:
            continue
        is_bold = False
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            part = part[2:-2]
            is_bold = True
        # Strip any leftover single * markers cleanly
        part = part.replace("**", "").replace("*", "")
        r = p.add_run(part)
        r.bold = is_bold
        r.italic = italic
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB
    return p


def add_h1(doc, title: str, page_break: bool = False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    # Bottom navy rule on Heading 1
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, title: str):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_h3(doc, title: str):
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     bold_rows: set[int] | None = None, total_rows: set[int] | None = None,
                     font_size: float = 8.2, caption: str | None = None, source: str | None = None):
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.bold = True
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, 45, 45, 55, 55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_tokens(str(h)))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = TOTAL_HEX if is_tot else (STRIPE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, 32, 32, 55, 55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(strip_md_tokens(str(val)))
            r.bold = is_bld
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB


def parse_md_section(md_text: str, heading_prefix: str) -> list[str]:
    """Extract clean lines belonging to a numbered ## section from Task 1 markdown."""
    lines = md_text.splitlines()
    out = []
    capture = False
    for line in lines:
        if line.startswith("## "):
            if line.startswith(f"## {heading_prefix}"):
                capture = True
                continue
            elif capture:
                break
        if capture:
            out.append(line)
    return out


def render_md_lines_to_docx(doc, lines: list[str]) -> None:
    """Convert markdown prose, ### headings, bullets, and tables into native Word objects (zero raw syntax)."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h2(doc, strip_md_tokens(line))
            i += 1
            continue
        if line.startswith("#### "):
            add_h3(doc, strip_md_tokens(line))
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            body = []
            for tl in tbl_lines[2:]:
                body.append([c.strip() for c in tl.strip("|").split("|")])
            add_styled_table(doc, headers, body, font_size=7.6)
            continue
        # Bullet or numbered list item
        if line.startswith("- ") or line.startswith("* "):
            add_rich_paragraph(doc, line[2:].strip(), font_size=9.3, space_after=3.5, indent_in=0.22, bullet_prefix="▪ ")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", line)
        if m_num:
            add_rich_paragraph(doc, m_num.group(2), font_size=9.3, space_after=3.5, indent_in=0.22, bullet_prefix=f"{m_num.group(1)} ")
            i += 1
            continue
        # Italic footnote line
        if line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            add_rich_paragraph(doc, line.strip("*"), font_size=8.2, space_after=4.5, italic=True)
            i += 1
            continue
        add_rich_paragraph(doc, line, font_size=9.5, space_after=4.5)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v, dec=1) -> str:
    if v is None:
        return "—"
    return f"{v*100:.{dec}f}%"


def build_report() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_rev = wb["Revenue Model"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_reg = wb["RegCapital"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    summary = json.loads((DATA_DIR / "model_summary.json").read_text())
    res_md = RES_MD_PATH.read_text(encoding="utf-8")

    doc = Document()

    # Page Margins: 0.75" L/R, 0.7" T/B -> 7.0" usable width (charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("NORTHERN TRUST CORPORATION (NASDAQ: NTRS)  |  INITIATING COVERAGE  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Running footer with DRAFT banner + Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Report Date: 2026-11-30   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # Set default Normal font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER PAGE
    # ==========================================================================
    # Draft Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner_tbl.rows[0].cells[0]
    bcell.width = Inches(7.0)
    set_cell_bg(bcell, WARN_HEX)
    set_cell_margins(bcell, 45, 45, 80, 80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.color.rgb = RED_RGB

    # Main Title Header Bar
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.rows[0].cells
    c_left.width = Inches(4.7)
    c_right.width = Inches(2.3)
    set_cell_bg(c_left, NAVY_HEX); set_cell_bg(c_right, NAVY_HEX)
    set_cell_margins(c_left, 70, 70, 90, 70); set_cell_margins(c_right, 70, 70, 70, 90)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  U.S. TRUST BANKS & WEALTH MANAGEMENT\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Northern Trust Corporation (NASDAQ: NTRS)")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.0); r2.bold = True; r2.font.color.rgb = WHITE_RGB
    pl2 = c_left.add_paragraph()
    pl2.paragraph_format.space_after = Pt(0)
    r3 = pl2.add_run("Premier UHNW Global Family Office & Custody Franchise Priced Fairly After Productivity Re-Rating")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.2); r3.italic = True; r3.font.color.rgb = WHITE_RGB

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(1)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14.5); rr1.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    rr2 = pr.add_run("12M Target Price: $168.00\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.0); rr2.bold = True; rr2.font.color.rgb = WHITE_RGB
    rr3 = pr.add_run("Current Price: $169.35 (-0.8% / +1.3% TSR)\nReport Date: 2026-11-30 | Close: 2026-11-27")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(7.8); rr3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Analyst & Key Market Data Strip
    meta_rows = [
        ["Analyst: [ANALYST NAME — REVIEW REQUIRED]", "Current Price (2026-11-27): $169.35", "12M Target (Raw): $168.00 ($168.41)", "Rating: HOLD (-0.8% / +1.3% TSR)"],
        ["SEC CIK: 0000073124 (Category II Bank)", "52-Week Range: $129.78 – $195.78", "Market Cap: $30,864.7M (182.25M sh)", "Fwd Div Yield: 2.08% ($3.52/sh)"],
        ["Discount Rate (Cost of Equity Ke): 10.56%", "Terminal Growth (g): 3.00% Base", "Bear / Base / Bull: $108 / $168 / $233", "Prob-Weighted Value: $166.22"],
    ]
    mtbl = doc.add_table(rows=3, cols=4)
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(mtbl)
    for i, rvals in enumerate(meta_rows):
        for j, val in enumerate(rvals):
            cell = mtbl.rows[i].cells[j]
            set_cell_bg(cell, HDR_HEX if i == 0 else STRIPE_HEX)
            set_cell_margins(cell, 30, 30, 50, 50)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.bold = (i == 0 or j == 3)
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = DARK_RGB

    # Page 1 Quantified Executive Bullets
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_after = Pt(3)
    bullets_p1 = [
        "**Initiate at HOLD ($168.00 Target Price; -0.8% Price Return / +1.3% TSR):** We value Northern Trust strictly on a 100% common-equity basis at Cost of Equity (Ke) = 10.56% (no industrial corporate WACC or EV/EBITDA), blending Excess-Capital Equity DDM (40%, $178.56), Residual Income (30%, $152.49), Justified P/TBV vs. ROTCE (15%, $167.91 at 2.37x FY27E TBVPS), and Forward P/E Comps (15%, $173.65 at 13.25x FY27E Core EPS). Following a +24.0% YTD rally, shares trade at 2.62x Q3 TBVPS ($64.67) and 12.92x FY27E Core EPS ($13.11), fairly reflecting strong execution.",
        "**Irreplaceable UHNW Global Family Office (GFO) Crown Jewel:** Unlike institutional-only custodians BNY and State Street, Northern Trust generates 44% of trust fees and nearly half of core segment pre-tax profits from Wealth Management (41.1% Q3 2026 pre-tax margin; $1.36T AUC/A; $535.9B AUM), led by GFO ($908B+ AUC; +15.5% YoY fee growth in Q3 2026). Paired with $18.45T Asset Servicing AUC/A, fee income represents ~70% of total revenue.",
        "**One Northern Trust Operating Leverage & AFS Repositioning Inflection:** Disciplined headcount (~23,800 FTEs) and cloud/workflow rationalization drove +600 bps of YoY core positive operating leverage in Q3 2026, compressing Core Efficiency Ratio from 76.1% (FY23) to 67.2% (FY26E) and 64.2% (FY31E). Meanwhile, Q2 2026 AFS repositioning cut -100 bps NII downside risk by more than half (from -$99M to -$42M), anchoring steady-state GAAP NIM near 1.75%.",
        "**Binding Tier 1 Leverage Post-Series D Redemption & $12.4B Capital Return:** Redeeming $500M ($493.5M carrying) Series D Preferred Stock on October 1, 2026 permanently reduces annual preferred dividends from $41.8M to $18.8M (Series E only) starting FY2027E while making Tier 1 Leverage (modeled at a 7.25% floor) the binding constraint ahead of CET1 (12.4% vs. 7.0% min). We model $12.37B in FY27E–FY31E dividends and excess-capital buybacks, shrinking diluted shares 22% and compounding Core EPS from $11.90 (FY26E) to $21.29 (FY31E).",
    ]
    for b in bullets_p1:
        add_rich_paragraph(doc, b, font_size=8.6, space_after=3.0, indent_in=0.14, bullet_prefix="■ ")

    # Page 1 Figure 1 Stock Chart (compact width 5.3" so Page 1 fits tightly)
    add_chart(
        doc, "chart_01_stock_price_performance.png",
        "Figure 1 — NTRS 24-Month Total Return Performance vs. Custody Peers & Market Benchmarks",
        "Yahoo Finance Adjusted Close (2024-11-27 to 2026-11-27). Market Close: $169.35.",
        width_in=5.2
    )

    # Page 1 Summary Financial Table (FY2023A–FY2028E live from Excel)
    p1_cols = ["C", "D", "E", "F", "G", "H"]
    p1_hdrs = ["Financial Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue (GAAP)"] + [fmt_m(ws_is[f"{c}17"].value) for c in p1_cols],
        ["Core Revenue (ex-Notable Items)"] + [fmt_m(ws_is[f"{c}18"].value) for c in p1_cols],
        ["Trust, Investment & Servicing Fees"] + [fmt_m(ws_is[f"{c}6"].value) for c in p1_cols],
        ["Net Interest Income (GAAP)"] + [fmt_m(ws_is[f"{c}14"].value) for c in p1_cols],
        ["Core Efficiency Ratio (%)"] + [fmt_pct(ws_is[f"{c}42"].value) for c in p1_cols],
        ["Net Income Applicable to Common (GAAP)"] + [fmt_m(ws_is[f"{c}35"].value) for c in p1_cols],
        ["Diluted EPS (GAAP, $/sh)"] + [f"${ws_is[f'{c}39'].value:.2f}" for c in p1_cols],
        ["Core Diluted EPS ($/sh)"] + [f"${ws_is[f'{c}40'].value:.2f}" for c in p1_cols],
        ["Return on Tangible Common Equity (ROTCE)"] + [fmt_pct(ws_is[f"{c}45"].value) for c in p1_cols],
        ["TBVPS ($/sh, EOP)"] + [f"${ws_bs[f'{c}45'].value:.2f}" for c in p1_cols],
        ["CET1 / Tier 1 Leverage (%)"] + [f"{ws_reg[f'{c}16'].value*100:.1f}% / {ws_reg[f'{c}18'].value*100:.1f}%" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, col_widths=[2.5, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        bold_rows={0, 5, 7, 8}, total_rows={6}, font_size=7.6,
        caption="Table 1 — Northern Trust Corporation Financial Summary (FY2023A–FY2028E)",
        source="FY2025 Form 10-K (2026-02-24), Q3 2026 Form 10-Q (2026-10-29), Audited Excel Model (NTRS_Financial_Model_2026-11-30.xlsx)."
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    add_h1(doc, "TABLE OF CONTENTS", page_break=True)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_rich_paragraph(doc, "Note: Update Word Table of Contents field (F9 / LibreOffice PDF export) to refresh dynamic page numbers.", font_size=8.2, italic=True)

    toc_guide = [
        ["Section 1", "Investment Thesis, Pillars Scorecard, Catalysts & Risk Assessment"],
        ["Section 2", "Company 101: Overview, History, Management & Governance, Products, GTM, Industry, Peers & TAM"],
        ["Section 3", "Financial Analysis, Projection Assumptions, Regulatory Capital & Bear/Base/Bull Scenarios"],
        ["Section 4", "Bank Equity Valuation: Cost of Equity (Ke), Excess-Capital DDM, Residual Income, P/TBV Regression & Comps"],
        ["Appendix A", "Extended 9-Year Financial Model Schedules (Cash Flow Statement & Basel III Capital Engine)"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable SEC EDGAR Hyperlinks)"],
        ["Appendix C", "Mandatory Disclosures, Methodology Notes & Important Disclaimers"],
    ]
    add_styled_table(doc, ["Section", "Contents"], toc_guide, col_widths=[1.4, 5.6], font_size=8.8)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS, SCORECARD & RISK SUMMARY
    # ==========================================================================
    add_h1(doc, "1. INVESTMENT THESIS, CATALYSTS & KEY RISKS", page_break=True)
    thesis_md = THESIS_MD_PATH.read_text(encoding="utf-8")
    add_h2(doc, "1.1 Core Investment Thesis & Rating Rationale")
    add_rich_paragraph(
        doc,
        "We initiate coverage of Northern Trust Corporation (NASDAQ: NTRS) with a **HOLD** rating and a **12-month price target of $168.00** "
        "(raw blended value: **$168.41**), representing **-0.8% price return** and **+1.3% total shareholder return** (including the 2.08% forward "
        "dividend yield of $3.52/share) relative to the November 27, 2026 closing price of **$169.35**. Northern Trust represents one of the highest-quality "
        "fiduciary franchises in global financial services, combining a $18.45 trillion institutional Asset Servicing platform with America's premier "
        "ultra-high-net-worth Wealth Management and Global Family Office (GFO) business ($1.36 trillion AUC/A; 41.1% Q3 2026 pre-tax margin) under "
        "a capital-efficient Category II non-G-SIB regulatory charter (0.0% G-SIB surcharge)."
    )
    add_rich_paragraph(
        doc,
        "Under Chairman & CEO Michael O'Grady and a realigned C-suite (CFO David Fox Jr., COO Peter Cherecwich, and Wealth President Jason Tyler), "
        "Northern Trust has decisively inflected its operational trajectory since FY2023. The *One Northern Trust* initiative delivered +600 bps of "
        "year-over-year core positive operating leverage in Q3 2026, compressing the Core Efficiency Ratio from 76.1% (FY2023) to 67.2% (FY2026E). "
        "Simultaneously, management used non-recurring proceeds from the second Visa Exchange Offer ($540.1M pre-tax gain across Q2–Q3 2026) to fund "
        "a $73.9M AFS debt securities repositioning that cut Northern Trust's -100 bps NII downside sensitivity by more than half (from -$99M to -$42M), "
        "and redeemed all $500M ($493.5M carrying value) of its 4.60% Series D Preferred Stock on October 1, 2026 — permanently reducing annual preferred "
        "stock dividends from $41.8M to $18.8M starting in FY2027E."
    )
    add_rich_paragraph(
        doc,
        "Despite these durable fundamental strengths, valuation discipline precludes a Buy rating at $169.35. Following a +24.0% year-to-date rally "
        "from $136.59 at YE2025, NTRS shares trade at **2.62x Q3 2026 TBVPS ($64.67)** and **12.92x our FY2027E Core Diluted EPS ($13.11)** (12.98x "
        "Street consensus of $13.05). Our 100% equity-level valuation triangulation at Cost of Equity (Ke = 10.56%) spans $152.49 (Residual Income) to "
        "$178.56 (Excess-Capital DDM), yielding a probability-weighted expected value of $166.22 across balanced Bear ($108, -36.2%), Base ($168, -0.8%), "
        "and Bull ($233, +37.6%) scenarios. We would become constructive buyers on pullbacks below **$146.00** (>= +15% upside to our $168 target) or "
        "upon evidence that AI/cloud automation drives Core Efficiency Ratio structurally below 64% ahead of our FY2031E forecast."
    )

    add_h2(doc, "1.2 Living Thesis Pillars Scorecard & Catalysts")
    pillar_rows = [
        ["1. UHNW / GFO Crown Jewel", "WM fees +7.2%-7.5%/yr; GFO +8.5%-10%; 39%-41% margin", "9M26 WM fees +10.0% YoY (Q3 GFO +15.5%); 41.1% Q3 margin", "On Track / Strong"],
        ["2. One Northern Trust Leverage", "Core Efficiency 70.5% (FY25) -> 66.8% (FY27E) -> 64.2% (FY31E)", "Q3 2026 +600 bps YoY core pos. operating leverage; FTEs 23.8K", "Improving"],
        ["3. NII & NIM Resilience", "GAAP NIM stabilizes 1.75%-1.78%; -100 bps shock < $50M", "Q3 26 GAAP NIM 1.80% (1.83% FTE); -100 bps shock cut to -$42M", "Strong"],
        ["4. Binding Tier 1 Leverage", "Defend >=7.25% T1 Lev & >=11.5% CET1; return ~$2.3B/yr", "Oct 1 Series D redemption makes T1 Lev (~7.4%) binding floor", "Watch"],
        ["5. Valuation Discipline", "Buy <= $146 (>=+15% upside); Hold in $150-$185 fair band", "Trades $169.35 (2.62x Q3 TBV / 12.9x FY27E EPS); -0.8% vs PT", "HOLD / Fair Value"],
    ]
    add_styled_table(
        doc, ["Thesis Pillar", "Model Expectation [ASSUMPTION]", "Current Evidence (Q3 2026)", "Status"],
        pillar_rows, col_widths=[1.45, 2.15, 2.35, 1.05], font_size=7.9,
        caption="Table 2 — Living Investment Thesis Scorecard (As of 2026-11-30)",
        source="Northern Trust Q3 2026 Form 10-Q (filed 2026-10-29) & Living Thesis (thesis.md)."
    )

    cat_rows = [
        ["Jan 2027 (Est.)", "Q4 2026 Earnings & FY27 Expense Guide", "First quarter post-Series D redemption & Nov 10 $2B notes; watch T1 Leverage (>=7.4%) & FY27 core expense guide (<=4.5%)."],
        ["Feb 2027", "FY2026 Form 10-K Filing", "Full-year U.S./Non-U.S. mix, GFO AUC/AUM disclosure, capitalized software amortization, and HTM unrealized loss runoff."],
        ["Apr 2027", "Q1 2027 Earnings & Annual Meeting", "First quarter reflecting normalized $4.7M quarterly preferred dividend (vs. $10.5M-$16.2M); target >= +150 bps pos. operating leverage."],
        ["Jun 2027", "Federal Reserve 2027 DFAST / SCB", "Confirmation of 2.5% Stress Capital Buffer floor for Oct 2027-Sep 2028 + Basel III Endgame operational-risk RWA clarity."],
        ["Jul 2027", "Q2 2027 Earnings & Dividend Review", "Expected annual common dividend raise (+7% to ~$0.94/qtr [ASSUMPTION]) and $2.5B buyback authorization update."],
    ]
    add_styled_table(
        doc, ["Expected Date", "Catalyst / Milestone", "Key Analytical Focus & Valuation Impact"],
        cat_rows, col_widths=[1.15, 2.05, 3.80], font_size=8.0,
        caption="Table 3 — 12-Month Catalyst Calendar",
        source="Northern Trust IR Schedule, Federal Reserve DFAST Calendar & Analyst Estimates [ASSUMPTION]."
    )

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    add_h1(doc, "2. COMPANY 101: BUSINESS, MANAGEMENT, INDUSTRY & COMPETITIVE LANDSCAPE", page_break=True)

    sec_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", ("chart_05_client_assets_auca_aum.png", "Figure 5 — Client Asset Scale: Total AUC/A ($T) & AUM ($T) (FY2023A–FY2031E)", "NTRS FY2025 10-K, Q3 2026 10-Q, Revenue Model Tab [ASSUMPTION].")),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", None),
        ("3. MANAGEMENT TEAM", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Segments & Fee Architecture", ("chart_06_wealth_gfo_crown_jewel.png", "Figure 6 — Wealth Management Crown Jewel: Private Wealth vs. Global Family Office (GFO)", "NTRS FY2025 10-K Tables 5 & 8, Q3 2026 10-Q Table 2, Analyst Model [ASSUMPTION].")),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers & Go-to-Market Strategy", ("chart_07_segment_profitability_margins.png", "Figure 7 — Segment Pre-Tax Margin Inflection: Wealth Mgmt (41.1%) vs. Asset Servicing (30.3%)", "NTRS FY2025 Form 10-K Note 31 Table 119 & Q3 2026 Form 10-Q Note 9.")),
        ("6. INDUSTRY OVERVIEW", "2.6 Global Custody & UHNW Wealth Industry Overview", ("chart_09_auc_asset_class_mix.png", "Figure 9 — Custodied Asset Class Allocation by Segment (Q3 2026 Actuals)", "NTRS Q3 2026 Form 10-Q Table 7 (filed 2026-10-29).")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Economic Moat", None),
        ("8. MARKET OPPORTUNITY", "2.8 Market Opportunity (TAM / SAM / SOM)", None),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", None),
    ]

    for md_prefix, h2_title, chart_spec in sec_map:
        add_h2(doc, h2_title)
        sec_lines = parse_md_section(res_md, md_prefix)
        render_md_lines_to_docx(doc, sec_lines)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_in=5.8)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS, REGCAPITAL & SCENARIOS
    # ==========================================================================
    add_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & REGULATORY CAPITAL", page_break=True)

    add_h2(doc, "3.1 Historical Performance & Core vs. Notable Items Reconciliation (FY2023A–9M 2026A)")
    add_rich_paragraph(
        doc,
        "Analyzing Northern Trust's financial trajectory requires explicitly separating recurring fiduciary and banking performance from substantial "
        "non-recurring items across FY2024–FY2026. In FY2024, GAAP revenue jumped +22.4% to $8,290.4M largely due to an $878.4M pre-tax gain from "
        "Northern Trust's participation in the First Visa Exchange Offer and a $68.1M equity investment gain, partially offset by a -$189.3M AFS "
        "securities repositioning loss (+$757.2M net notable revenue; Core Revenue = $7,533.2M, +8.5% YoY). In FY2025, GAAP revenue declined optically "
        "by -2.5% to $8,086.4M as the Visa gain rolled off, yet **Core Revenue expanded +7.6% YoY to $8,105.6M** while Core Efficiency Ratio improved "
        "nearly 300 bps from 73.4% to 70.5%."
    )
    add_rich_paragraph(
        doc,
        "Operating momentum accelerated dramatically in 9M 2026: GAAP revenue reached $7,198.1M (+20.7% YoY), incorporating +$540.1M in Second Visa "
        "Exchange Offer gains ($525.4M in Q2 + $14.7M incremental in Q3), a +$34.0M Q3 gain on divesting the non-core guardianship services business, "
        "and a -$73.9M Q2 AFS portfolio repositioning loss (+$500.2M net notable revenue). Excluding notable items, **9M 2026 Core Revenue surged +12.3% "
        "YoY to $6,697.9M**, propelled by +9.5% Trust Fee growth ($4,063.9M), +61.5% FX Trading growth ($268.9M), and +13.1% GAAP NII expansion "
        "($2,000.9M). Meanwhile, 9M 2026 Core Noninterest Expense (excluding $61.5M software dispositions, $51.0M severance, and the $33.1M Invested as One "
        "employee equity grant) rose just +5.6% YoY to $4,493.7M — delivering **+670 bps of core positive operating leverage** and lifting Core Diluted "
        "EPS toward $11.90 for FY2026E (+32.4% YoY vs. FY2025 Core EPS of $8.99)."
    )

    add_chart(
        doc, "chart_02_revenue_core_vs_gaap.png",
        "Figure 2 — Consolidated GAAP vs. Core Revenue Trajectory & Core YoY Growth (FY2023A–FY2031E)",
        "NTRS FY2025 Form 10-K, Q3 2026 Form 10-Q, Income Statement Tab [ASSUMPTION].", width_in=5.8
    )

    # Full Income Statement Table (FY2023A–FY2031E)
    all_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]
    yr_hdrs = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Trust, Investment & Servicing Fees"] + [f"{ws_is[f'{c}6'].value:,.1f}" for c in all_cols],
        ["FX Trading & Core Other Noninterest Inc."] + [f"{(ws_is[f'{c}7'].value+ws_is[f'{c}8'].value+ws_is[f'{c}9'].value):,.1f}" for c in all_cols],
        ["Notable Revenue Items (Visa / AFS)"] + [f"{ws_is[f'{c}10'].value:,.1f}" for c in all_cols],
        ["Net Interest Income (GAAP)"] + [f"{ws_is[f'{c}14'].value:,.1f}" for c in all_cols],
        ["Total Revenue (GAAP)"] + [f"{ws_is[f'{c}17'].value:,.1f}" for c in all_cols],
        ["Core Revenue (ex-Notable Items)"] + [f"{ws_is[f'{c}18'].value:,.1f}" for c in all_cols],
        ["Provision for Credit Losses"] + [f"{ws_is[f'{c}21'].value:,.1f}" for c in all_cols],
        ["Total Noninterest Expense (GAAP)"] + [f"{ws_is[f'{c}30'].value:,.1f}" for c in all_cols],
        ["Income Before Income Taxes (GAAP)"] + [f"{ws_is[f'{c}31'].value:,.1f}" for c in all_cols],
        ["Provision for Income Taxes"] + [f"{ws_is[f'{c}32'].value:,.1f}" for c in all_cols],
        ["Net Income (GAAP)"] + [f"{ws_is[f'{c}33'].value:,.1f}" for c in all_cols],
        ["Less: Preferred Stock Dividends"] + [f"({ws_is[f'{c}34'].value:,.1f})" for c in all_cols],
        ["Net Income Applicable to Common"] + [f"{ws_is[f'{c}35'].value:,.1f}" for c in all_cols],
        ["Weighted Avg Diluted Shares (M)"] + [f"{ws_is[f'{c}38'].value:,.1f}" for c in all_cols],
        ["Diluted EPS (GAAP, $/sh)"] + [f"${ws_is[f'{c}39'].value:.2f}" for c in all_cols],
        ["Core Diluted EPS ($/sh)"] + [f"${ws_is[f'{c}40'].value:.2f}" for c in all_cols],
        ["Core Efficiency Ratio (%)"] + [fmt_pct(ws_is[f"{c}42"].value) for c in all_cols],
        ["ROTCE (%)"] + [fmt_pct(ws_is[f"{c}45"].value) for c in all_cols],
        ["Memo: Stock-Based Comp (Expensed)"] + [f"{ws_is[f'{c}46'].value:,.1f}" for c in all_cols],
    ]
    add_styled_table(
        doc, ["Income Statement ($M)"] + yr_hdrs, is_rows,
        col_widths=[2.05] + [0.55] * 9, bold_rows={4, 5, 10, 12, 15, 16, 17}, total_rows={14}, font_size=7.0,
        caption="Table 4 — Consolidated Income Statement & Core Profitability (FY2023A–FY2031E Base Case)",
        source="FY2025 Form 10-K, Q3 2026 Form 10-Q, Audited Model (Income Statement Tab). SBC strictly expensed in Compensation."
    )

    add_h2(doc, "3.2 Revenue Drivers: Trust Fees, Geography & NII / NIM Dynamics")
    add_rich_paragraph(
        doc,
        "In our Base Case [ASSUMPTION], **Core Revenue compounds at a 5.2% CAGR from FY2026E ($8,963.9M) to FY2031E ($11,564.2M)**, anchored by "
        "steady 6.3% annual Trust Fee compounding ($5,457.9M to $7,393.5M). We project Asset Servicing AUC/A growing 5.8% annually ($18.82T FY26E to "
        "$24.96T FY31E) with modest -0.8% annual custody fee-rate compression partially mitigated by faster-growing private capital/alternatives servicing "
        "and Whole Office middle-office mandates. Wealth Management remains the growth engine, with AUC/A expanding 7.2% annually and Global Family Office "
        "(GFO) fees compounding ~8.7% annually ($462.2M FY26E to $701.4M FY31E) on durable UHNW client inflows and multi-generational retention."
    )
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3 — Core Revenue Mix by Business Stream (FY2023A–FY2031E)",
        "NTRS FY2025 10-K, Q3 2026 10-Q, Revenue Model Tab [ASSUMPTION].", width_in=5.8
    )
    add_chart(
        doc, "chart_08_asset_servicing_fee_breakdown.png",
        "Figure 8 — Asset Servicing Trust Fee Breakdown by Sub-Line (FY2023A–FY2031E)",
        "NTRS FY2025 10-K Table 5, Q3 2026 10-Q Table 2, Revenue Model Tab [ASSUMPTION].", width_in=5.8
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4 — Consolidated Revenue by Geography: U.S. (~70%) vs. Non-U.S. (~30%)",
        "NTRS FY2025 Form 10-K Note 31 Table 120 (filed 2026-02-24) & Revenue Model Tab [ASSUMPTION].", width_in=5.8
    )

    add_rich_paragraph(
        doc,
        "**Net Interest Income & Deposit Beta Architecture:** Average Interest-Earning Assets expanded +6.9% YoY in 9M 2026 to $150.8B alongside "
        "improving deposit mix (Noninterest-Bearing deposits rose +13.5% YoY to $18.9B, or 14.9% of average deposits) and a -59 bps YoY drop in average "
        "interest-bearing deposit costs (from 2.74% to 2.15%). Crucially, management's Q2 2026 AFS debt securities repositioning (-$73.9M realized loss) "
        "extended duration and slashed Northern Trust's 12-month -100 bps NII sensitivity from -$99M (Sept 30, 2025) to just -$42M (Sept 30, 2026; Q3 2026 "
        "10-Q Table 28). Combined with steady runoff of $21.6B legacy low-yielding HTM securities (1.86% avg yield) into higher-yielding AFS assets, we "
        "model GAAP NIM stabilizing cleanly at **1.75%** across FY2028E–FY2031E (down only 5 bps from Q3 2026's 1.80%), driving GAAP NII from $2,676.0M "
        "(FY2026E) to $3,167.3M (FY2031E)."
    )
    add_chart(
        doc, "chart_11_nii_nim_trajectory.png",
        "Figure 11 — Net Interest Income ($M) & GAAP / FTE Net Interest Margin (FY2023A–FY2031E)",
        "NTRS FY2025 10-K Table 21, Q3 2026 10-Q Table 15, Revenue Model Tab [ASSUMPTION].", width_in=5.8
    )
    add_chart(
        doc, "chart_12_deposit_mix_rate_sensitivity.png",
        "Figure 12 — Average Deposit Funding Mix & Interest Rate Sensitivity (Pre vs. Post AFS Repositioning)",
        "NTRS Q3 2026 Form 10-Q Table 28 (filed 2026-10-29) & Revenue Model Tab [ASSUMPTION].", width_in=5.9
    )

    add_h2(doc, "3.3 Expense Discipline, Operating Leverage & EPS / ROTCE Compounding")
    add_rich_paragraph(
        doc,
        "Following FY2024–FY2026 restructuring actions (severance, software write-offs, and Enterprise COO centralization under Peter Cherecwich), we "
        "model Core Compensation & Benefits growing 4.6%/yr and Core Technology/Equipment/Software growing 4.8%/yr across FY2027E–FY2031E [ASSUMPTION]. "
        "This disciplined ~4.5% total expense growth against ~5.3% core revenue growth delivers steady positive operating leverage, compressing the "
        "Core Efficiency Ratio from **67.2% (FY2026E)** to **66.8% (FY2027E)** and **64.2% (FY2031E)** while expanding GAAP Pre-Tax Margin to 35.6%. "
        "Stock-Based Compensation ($126.5M FY25; $131M–$153M FY27E–FY31E) remains strictly expensed inside GAAP Compensation & Benefits — never added "
        "back to inflate profitability. Combined with the October 1, 2026 Series D Preferred redemption (-$23.0M/yr permanent preferred dividend savings) "
        "and ~4.5%–5.0% annual share-count reduction, Core Diluted EPS compounds at a **12.3% 5-year CAGR** from $11.90 (FY2026E) to **$21.29 (FY2031E)**, "
        "sustaining ROTCE of **19.4%–22.5%** — roughly +900 to +1,200 bps above Northern Trust's 10.56% Cost of Equity."
    )
    add_chart(
        doc, "chart_10_efficiency_ratio_operating_leverage.png",
        "Figure 10 — 'One Northern Trust' Operating Leverage: Core Efficiency Ratio & Pre-Tax Margin",
        "NTRS FY2025 10-K, Q3 2026 10-Q, Income Statement Tab [ASSUMPTION].", width_in=5.8
    )
    add_chart(
        doc, "chart_13_eps_rotce_compounding.png",
        "Figure 13 — Diluted EPS Compounding & ROTCE Spread Above Cost of Equity (Ke = 10.56%)",
        "NTRS FY2025 10-K, Q3 2026 10-Q, Income Statement & WACC Tabs [ASSUMPTION].", width_in=5.8
    )

    add_h2(doc, "3.4 Balance Sheet, Basel III Regulatory Capital & Binding Tier 1 Leverage Constraint")
    add_rich_paragraph(
        doc,
        "A defining feature of institutional trust-bank modeling is capturing **Tier 1 Leverage as the binding regulatory capital constraint**. "
        "Because Northern Trust holds large low-risk central bank reserves ($37.8B at Q3 2026; 0% risk weight) and high-grade Agency/Treasury AFS "
        "securities, its Standardized CET1 ratio (12.4% at Q3 2026; 12.5% FY2026E) sits ~540 bps above its 7.0% Federal Reserve regulatory minimum "
        "(4.5% base + 2.5% Stress Capital Buffer locked through September 30, 2027). However, on October 1, 2026, Northern Trust redeemed all $500M "
        "($493.5M carrying) of its 4.60% Series D Preferred Stock, reducing Additional Tier 1 Capital from $816M to ~$340M (Series E only) and lowering "
        "its Tier 1 Leverage ratio from 7.8% (Q3 2026) to ~7.55% (FY2026E). Simultaneously, on November 10, 2026, NTRS issued $2.0B in Senior Notes "
        "($1.0B 5.300% due 2031 + $1.0B 5.700% due 2036, Form 8-K) to fortify parent liquidity."
    )
    add_rich_paragraph(
        doc,
        "Under our management operating floors (**11.5% Standardized CET1** and **7.25% Tier 1 Leverage**), **Tier 1 Leverage is the binding capital "
        "constraint in every forecast year (FY2027E–FY2031E)**. Even respecting this strict 7.25% leverage floor, Northern Trust's high-ROTCE capital "
        "generation funds **$12.37 billion in cumulative common capital return across FY2027E–FY2031E** ($3.46B in common dividends growing 7%/yr + "
        "$8.91B in excess-capital share repurchases), retiring ~22% of diluted shares while compounding TBVPS from **$60.64 (FY2025A)** to **$70.86 "
        "(FY2027E)** and **$101.02 (FY2031E)**."
    )

    bs_rows = [
        ["Cash, Due from Banks & Central Bank Dep."] + [f"{(ws_bs[f'{c}6'].value+ws_bs[f'{c}7'].value):,.0f}" for c in all_cols],
        ["Debt Securities (AFS + HTM)"] + [f"{(ws_bs[f'{c}10'].value+ws_bs[f'{c}11'].value):,.0f}" for c in all_cols],
        ["Total Loans (Gross)"] + [f"{ws_bs[f'{c}12'].value:,.0f}" for c in all_cols],
        ["Total Assets"] + [f"{ws_bs[f'{c}17'].value:,.0f}" for c in all_cols],
        ["Total Client Deposits"] + [f"{ws_bs[f'{c}21'].value:,.0f}" for c in all_cols],
        ["Senior Notes & Long-Term Debt"] + [f"{(ws_bs[f'{c}24'].value+ws_bs[f'{c}25'].value):,.0f}" for c in all_cols],
        ["Total Liabilities"] + [f"{ws_bs[f'{c}27'].value:,.0f}" for c in all_cols],
        ["Preferred Stock (Series D Redeemed Oct 1)"] + [f"{(ws_bs[f'{c}29'].value+ws_bs[f'{c}30'].value):,.1f}" for c in all_cols],
        ["Common Stockholders' Equity"] + [f"{ws_bs[f'{c}35'].value:,.1f}" for c in all_cols],
        ["Tangible Common Equity (TCE)"] + [f"{ws_bs[f'{c}41'].value:,.1f}" for c in all_cols],
        ["Book Value Per Share (BVPS, $)"] + [f"${ws_bs[f'{c}44'].value:.2f}" for c in all_cols],
        ["Tangible Book Value Per Share (TBVPS, $)"] + [f"${ws_bs[f'{c}45'].value:.2f}" for c in all_cols],
        ["Balance Check (Assets - Liab - Eq)"] + [f"{ws_bs[f'{c}38'].value:.2f}" for c in all_cols],
    ]
    add_styled_table(
        doc, ["Balance Sheet ($M)"] + yr_hdrs, bs_rows,
        col_widths=[2.05] + [0.55] * 9, bold_rows={3, 6, 8, 9, 11}, total_rows={12}, font_size=7.0,
        caption="Table 5 — Consolidated Balance Sheet Highlights & Per-Share Book Value (FY2023A–FY2031E)",
        source="FY2025 & FY2024 Form 10-K, Q3 2026 Form 10-Q, Form 8-K (2026-11-10), Balance Sheet Tab (Check = 0.00 across Bear/Base/Bull)."
    )

    add_chart(
        doc, "chart_15_regulatory_capital_binding_floor.png",
        "Figure 15 — Basel III Standardized CET1 vs. Binding Tier 1 Leverage Ratio Floor",
        "NTRS FY2025 10-K Note 32, Q3 2026 10-Q, RegCapital Tab [ASSUMPTION].", width_in=5.9
    )
    add_chart(
        doc, "chart_16_capital_return_share_reduction.png",
        "Figure 16 — Annual Common Capital Returned ($12.4B FY27E–31E) & Share Count Reduction",
        "NTRS FY2025 10-K, Q3 2026 10-Q, RegCapital & Balance Sheet Tabs [ASSUMPTION].", width_in=5.8
    )
    add_chart(
        doc, "chart_17_tbvps_bvps_compounding.png",
        "Figure 17 — Tangible Book Value Compounding ($50 -> $101) & Series D Preferred Dividend Step-Down",
        "NTRS FY2025 10-K, Q3 2026 10-Q Note 10, Balance Sheet & IS Tabs [ASSUMPTION].", width_in=5.8
    )

    add_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis")
    sc = summary["scenarios"]
    sc_rows = [
        ["AS / WM AUC/A Annual Growth", "3.0% / 4.0%", "5.8% / 7.2%", "8.2% / 9.8%"],
        ["Steady-State GAAP NIM (FY28E–31E)", "1.55%", "1.75%", "1.90%"],
        ["FY2027E -> FY2031E Core Revenue ($M)", f"${sc['Bear']['rev_27']:,.0f} -> ${sc['Bear']['rev_31']:,.0f}", f"${sc['Base']['rev_27']:,.0f} -> ${sc['Base']['rev_31']:,.0f}", f"${sc['Bull']['rev_27']:,.0f} -> ${sc['Bull']['rev_31']:,.0f}"],
        ["FY2027E -> FY2031E Core Efficiency Ratio", f"{sc['Bear']['eff_27']:.1f}% -> {sc['Bear']['eff_31']:.1f}%", f"{sc['Base']['eff_27']:.1f}% -> {sc['Base']['eff_31']:.1f}%", f"{sc['Bull']['eff_27']:.1f}% -> {sc['Bull']['eff_31']:.1f}%"],
        ["FY2027E -> FY2031E Core Diluted EPS", f"${sc['Bear']['eps_27']:.2f} -> ${sc['Bear']['eps_31']:.2f}", f"${sc['Base']['eps_27']:.2f} -> ${sc['Base']['eps_31']:.2f}", f"${sc['Bull']['eps_27']:.2f} -> ${sc['Bull']['eps_31']:.2f}"],
        ["FY2027E -> FY2031E ROTCE (%)", f"{sc['Bear']['rotce_27']:.1f}% -> {sc['Bear']['rotce_31']:.1f}%", f"{sc['Base']['rotce_27']:.1f}% -> {sc['Base']['rotce_31']:.1f}%", f"{sc['Bull']['rotce_27']:.1f}% -> {sc['Bull']['rotce_31']:.1f}%"],
        ["Terminal Growth Rate (g)", "2.25%", "3.00%", "3.50%"],
        ["Blended 12M Target Price (Rounded)", f"${sc['Bear']['target_rounded']}.00 ({sc['Bear']['implied_return']*100:+.1f}%)", f"${sc['Base']['target_rounded']}.00 ({sc['Base']['implied_return']*100:+.1f}%)", f"${sc['Bull']['target_rounded']}.00 ({sc['Bull']['implied_return']*100:+.1f}%)"],
    ]
    add_styled_table(
        doc, ["Scenario Metric [ASSUMPTION]", "Bear Case (25% Prob)", "Base Case (55% Prob)", "Bull Case (20% Prob)"],
        sc_rows, col_widths=[2.35, 1.55, 1.55, 1.55], bold_rows={4, 5}, total_rows={7}, font_size=8.0,
        caption="Table 6 — Bear / Base / Bull Scenario Comparison (Probability-Weighted Target: $166.22)",
        source="Audited Model Scenarios Tab (Case 1 / Case 2 / Case 3 live toggle; BS & CF checks = 0.00 in all cases)."
    )
    add_chart(
        doc, "chart_14_scenario_eps_comparison.png",
        "Figure 14 — Bear / Base / Bull Core Diluted EPS Trajectory (FY2025A–FY2031E)",
        "NTRS Financial Model Scenarios Tab [ASSUMPTION].", width_in=5.8
    )

    # ==========================================================================
    # SECTION 4: BANK EQUITY VALUATION ANALYSIS
    # ==========================================================================
    add_h1(doc, "4. BANK EQUITY VALUATION ANALYSIS (100% EQUITY-LEVEL AT Ke = 10.56%)", page_break=True)

    add_h2(doc, "4.1 Cost of Equity (Ke) Build — Why Corporate WACC & EV/EBITDA Are Invalid for Banks")
    add_rich_paragraph(
        doc,
        "For deposit-taking custody and private wealth banks, customer deposits ($132.2B) and wholesale borrowings are operating raw materials used "
        "to fund interest-earning reserves, securities, and private loans — not corporate capital-structure financing. Consequently, Enterprise Value / "
        "EBITDA and corporate WACC are analytically invalid. We value Northern Trust strictly on a **100% Common Equity basis** discounted at the "
        "**CAPM Cost of Equity (Ke = 10.561%)** using strict end-of-year (EOY) discounting across FY2027E–FY2031E."
    )
    ke_rows = [
        ["Risk-Free Rate (US 10Y Treasury Yield, ^TNX)", f"{ws_wacc['C6'].value*100:.3f}%", "Yahoo Finance ^TNX official close on 2026-11-27"],
        ["Raw 60-Month Monthly OLS Beta (NTRS vs. ^GSPC)", f"{ws_wacc['C7'].value:.4f}", "60-month monthly returns OLS thru 2026-11-27 (yfinance 5Y: 1.214)"],
        ["Blume-Adjusted Equity Beta (2/3 Raw + 1/3 * 1.0)", f"{ws_wacc['C8'].value:.4f}", "Standard institutional mean-reversion adjustment"],
        ["Equity Risk Premium (ERP)", f"{ws_wacc['C9'].value*100:.2f}%", "Institutional long-term U.S. ERP [ASSUMPTION]"],
        ["Cost of Common Equity (Ke = Rf + Beta * ERP)", f"{ws_wacc['C18'].value*100:.2f}%", "100% Equity Weight (Debt = 0%, Preferred Deducted in NI)"],
    ]
    add_styled_table(
        doc, ["CAPM Cost of Equity Component", "Value", "Source / Basis"],
        ke_rows, col_widths=[2.8, 1.0, 3.2], total_rows={4}, font_size=8.2,
        caption="Table 7 — Cost of Common Equity (Ke) Build (WACC Tab)",
        source="Yahoo Finance (^TNX, NTRS, ^GSPC) as of 2026-11-27 & Audited Model WACC Tab."
    )

    add_h2(doc, "4.2 Method 1 (40% Weight): Excess-Capital Equity DDM ($178.56) & Sensitivity Analysis")
    add_rich_paragraph(
        doc,
        "Our Excess-Capital Equity DDM discounts NTRS's sustainable annual common capital distributions (Common Dividends + Excess-Capital Share Buybacks, "
        "strictly bounded by both the 11.5% CET1 and 7.25% Tier 1 Leverage operating floors) across FY2027E–FY2031E at Ke = 10.561% (EOY t = 1..5), adding "
        "FY2026E initial excess CET1 ($470.9M) and a perpetuity terminal value (g = 3.00%, implying a conservative 12.26x Exit P/E on FY2031E NI to Common). "
        "PV of Explicit Cash Flows ($9,153.9M, 28.1%) + Initial Excess Capital ($470.9M, 1.4%) + PV of Terminal Value ($22,918.0M, 70.4%) yields "
        "**$32,542.9M** total implied equity value, or **$178.56 / share** (+5.4% vs. $169.35). We disclose transparently that Terminal Value comprises "
        "70.4% of Equity Value (marginally above the 50%–70% mature-company diagnostic benchmark due to NTRS's high-ROE compounding profile); cross-checking "
        "with a 13.0x Exit P/E Terminal Value (0% weight) yields **$186.17 / share**, confirming our perpetuity DDM is conservative."
    )
    # 5x5 Sensitivity Table from Excel
    sens_hdrs = ["Ke \\ Terminal g"] + [f"{g*100:.2f}%" for g in summary["sens_g"]]
    sens_rows = []
    for k_val, row_p in zip(summary["sens_ke"], summary["sens_grid"]):
        sens_rows.append([f"{k_val*100:.2f}%"] + [f"${v:.2f}" for v in row_p])
    add_styled_table(
        doc, sens_hdrs, sens_rows, col_widths=[1.5] + [1.1] * 5, bold_rows={2}, font_size=8.2,
        caption="Table 8 — Live 5x5 Excess-Capital Equity DDM Sensitivity Matrix ($/share, Center = $178.56)",
        source="Audited Model DCF Tab (Rows 67–72, live explicit EOY formulas — zero What-If data tables)."
    )
    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 28 — Excess-Capital Equity DDM 5x5 Sensitivity Heatmap (Ke vs. Terminal Growth g)",
        "Audited Model DCF Tab (Base Center = $178.56 vs. Current Price $169.35).", width_in=5.4
    )

    add_h2(doc, "4.3 Method 2 (30% Weight): Residual Income / Excess Return Model ($152.49)")
    add_rich_paragraph(
        doc,
        "Anchoring equity value directly to FY2026E Tangible Common Equity ($11,849.6M, 42.6% of total value) and adding the present value of explicit "
        "FY2027E–FY2031E economic profits above Ke ($4,962.6M, 17.9%) plus fade-adjusted terminal residual income (80% persistence factor at g = 3.00%, "
        "$10,979.3M, 39.5%) generates **$27,791.4M** in implied common equity value, or **$152.49 / share** (2.35x FY2026E TBV). The Residual Income "
        "framework acts as an essential conservative counterbalance against paying peak-cycle multiples."
    )
    add_chart(
        doc, "chart_29_ddm_ri_value_bridge.png",
        "Figure 29 — Dual-Panel Intrinsic Equity Value Bridges: Excess-Capital DDM ($178.56) & Residual Income ($152.49)",
        "Audited Model DCF Tab (Ke = 10.56%, g = 3.00%, 182.25M Diluted Shares).", width_in=5.9
    )

    add_h2(doc, "4.4 Methods 3 & 4 (30% Combined): Justified P/TBV Regression ($167.91) & Forward P/E Comps ($173.65)")
    add_rich_paragraph(
        doc,
        "Across 8 comparable custody, wealth, and money-center banks with positive tangible common equity (BNY, STT, JPM, MS, GS, SCHW, BAC, C; "
        "BlackRock excluded as NM due to -$4.2B TCE from acquisition goodwill), live OLS regression of **P/TBV vs. LTM ROTCE** achieves an exceptional "
        "**R-squared of 0.9656** (P/TBV = -0.825 + 17.474 * ROTCE). Applied to NTRS's 19.4% FY2027E ROTCE, peer OLS implies **2.57x P/TBV**, while "
        "theoretical Gordon Justified P/TBV = (ROTCE - g)/(Ke - g) implies **2.17x**. Blending both 50/50 gives **2.37x** on FY2027E TBVPS ($70.86), "
        "yielding **$167.91 / share** (15% weight). On Forward P/E (15% weight), applying **13.25x** (between BNY's 14.34x and MS/JPM's 12.5x–12.6x) "
        "to our FY2027E Core Diluted EPS ($13.11) yields **$173.65 / share**."
    )

    # Full Comparable Companies Table from Excel (including mandatory Max / 75th / Median / 25th / Min!)
    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap ($B)", "P/B", "P/TBV", "LTM ROTCE", "Fwd P/E", "Eff. Ratio"]
    comp_rows = []
    for r in range(5, 14):
        lbl = ws_comp[f"B{r}"].value
        px = f"${ws_comp[f'C{r}'].value:.2f}"
        mc = f"${ws_comp[f'D{r}'].value/1000:.1f}B"
        pb = f"{ws_comp[f'H{r}'].value:.2f}x" if isinstance(ws_comp[f"H{r}"].value, (int, float)) else "NM"
        ptbv = f"{ws_comp[f'I{r}'].value:.2f}x" if isinstance(ws_comp[f"I{r}"].value, (int, float)) else "NM"
        rot = fmt_pct(ws_comp[f"K{r}"].value) if isinstance(ws_comp[f"K{r}"].value, (int, float)) else "NM"
        fpe = f"{ws_comp[f'M{r}'].value:.2f}x" if isinstance(ws_comp[f"M{r}"].value, (int, float)) else "NM"
        eff = fmt_pct(ws_comp[f"N{r}"].value)
        comp_rows.append([lbl, px, mc, pb, ptbv, rot, fpe, eff])
    for r in range(15, 20):
        lbl = ws_comp[f"B{r}"].value
        pb = f"{ws_comp[f'H{r}'].value:.2f}x"
        ptbv = f"{ws_comp[f'I{r}'].value:.2f}x"
        rot = fmt_pct(ws_comp[f"K{r}"].value)
        fpe = f"{ws_comp[f'M{r}'].value:.2f}x"
        eff = fmt_pct(ws_comp[f"N{r}"].value)
        comp_rows.append([lbl, "—", "—", pb, ptbv, rot, fpe, eff])
    # Target NTRS row
    comp_rows.append([
        "Northern Trust (NTRS — Target)", f"${ws_comp['C21'].value:.2f}", f"${ws_comp['D21'].value/1000:.1f}B",
        f"{ws_comp['H21'].value:.2f}x", f"{ws_comp['I21'].value:.2f}x", fmt_pct(ws_comp["K21"].value),
        f"{ws_comp['M21'].value:.2f}x", fmt_pct(ws_comp["N21"].value)
    ])
    add_styled_table(
        doc, comp_hdrs, comp_rows, col_widths=[2.15, 0.65, 0.78, 0.62, 0.68, 0.72, 0.68, 0.72],
        bold_rows={11}, total_rows={14}, font_size=7.4,
        caption="Table 9 — Comparable Company Analysis & Quartile Benchmarks (Market Close: 2026-11-27)",
        source="SEC EDGAR Q3 2026 Form 10-Q Filings (2026-09-30) & Yahoo Finance (2026-11-27); BLK P/TBV & ROTCE = NM (negative TCE)."
    )
    add_chart(
        doc, "chart_30_ptbv_vs_rotce_regression.png",
        "Figure 30 — Peer Bank Valuation Regression: P/TBV vs. ROTCE (R² = 0.9656)",
        "SEC EDGAR Q3 2026 10-Q Filings & Yahoo Finance Close 2026-11-27.", width_in=5.8
    )
    add_chart(
        doc, "chart_31_peer_fwd_pe_efficiency.png",
        "Figure 31 — Peer Comparison: Forward P/E Multiple & Operating Efficiency Ratio",
        "SEC EDGAR Q3 2026 10-Q Filings & Yahoo Finance Consensus (2026-11-27).", width_in=5.9
    )

    add_h2(doc, "4.5 Valuation Reconciliation, Football Field & 12-Month Target Price ($168.00)")
    val_rows = []
    for r in range(6, 11):
        val_rows.append([
            ws_val[f"B{r}"].value, f"{ws_val[f'D{r}'].value*100:.0f}%",
            f"${ws_val[f'F{r}'].value:.2f}", f"${ws_val[f'C{r}'].value:.2f}",
            f"${ws_val[f'G{r}'].value:.2f}", f"${ws_val[f'E{r}'].value:.2f}"
        ])
    val_rows.append([
        "Blended 12-Month Target Price (Raw / Rounded $168)", "100%",
        f"${ws_val['F12'].value:.2f}", f"${ws_val['C12'].value:.2f}",
        f"${ws_val['G12'].value:.2f}", f"${ws_val['C12'].value:.2f}"
    ])
    add_styled_table(
        doc, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted ($/sh)"],
        val_rows, col_widths=[2.70, 0.65, 0.85, 0.90, 0.90, 1.00], total_rows={5}, font_size=8.0,
        caption="Table 10 — Triangulated 12-Month Equity Valuation Summary (HOLD — $168.00 Target)",
        source="Audited Model Valuation Summary Tab (NTRS_Financial_Model_2026-11-30.xlsx)."
    )
    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 32 — Northern Trust Corporation (NTRS) Equity Valuation Football Field ($/share)",
        "Audited Model Valuation Summary Tab (2026-11-30); Current Price $169.35 vs. Target $168.00 (HOLD).", width_in=5.9
    )

    # ==========================================================================
    # APPENDICES A, B & C (EXTENDED TABLES, CLICKABLE SOURCES & DISCLOSURES)
    # ==========================================================================
    add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES (FY2023A–FY2031E)", page_break=True)
    reg_rows = [
        ["Common Stockholders' Equity (EOP)"] + [f"{ws_reg[f'{c}6'].value:,.1f}" for c in all_cols],
        ["Common Equity Tier 1 (CET1) Capital"] + [f"{ws_reg[f'{c}8'].value:,.1f}" for c in all_cols],
        ["Additional Tier 1 Capital (Preferred)"] + [f"{ws_reg[f'{c}9'].value:,.1f}" for c in all_cols],
        ["Total Tier 1 Capital"] + [f"{ws_reg[f'{c}10'].value:,.1f}" for c in all_cols],
        ["Standardized Risk-Weighted Assets (RWA)"] + [f"{ws_reg[f'{c}11'].value:,.0f}" for c in all_cols],
        ["Adjusted Avg Total Assets (Lev. Denom.)"] + [f"{ws_reg[f'{c}12'].value:,.0f}" for c in all_cols],
        ["CET1 Ratio (Standardized, %)"] + [fmt_pct(ws_reg[f"{c}16"].value, 2) for c in all_cols],
        ["Tier 1 Leverage Ratio (%)"] + [fmt_pct(ws_reg[f"{c}18"].value, 2) for c in all_cols],
        ["Common Dividends Paid ($M)"] + [f"{ws_reg[f'{c}23'].value:,.1f}" for c in all_cols],
        ["Excess-Capital Share Buybacks ($M)"] + [f"{ws_reg[f'{c}24'].value:,.1f}" for c in all_cols],
        ["Total Common Capital Returned ($M)"] + [f"{ws_reg[f'{c}25'].value:,.1f}" for c in all_cols],
        ["Binding Capital Constraint"] + [str(ws_reg[f"{c}28"].value).replace("Tier 1 Leverage", "T1 Lev") for c in all_cols],
    ]
    add_styled_table(
        doc, ["Regulatory Capital ($M)"] + yr_hdrs, reg_rows,
        col_widths=[2.05] + [0.55] * 9, bold_rows={1, 6, 7}, total_rows={10}, font_size=6.9,
        caption="Table A1 — Basel III Regulatory Capital & Excess-Capital Return Engine (FY2023A–FY2031E)",
        source="FY2025 10-K Note 32, Q3 2026 10-Q, RegCapital Tab [ASSUMPTION]."
    )

    cf_rows = [
        ["Net Income (GAAP)"] + [f"{ws_cf[f'{c}6'].value:,.1f}" for c in all_cols],
        ["Depreciation & Amortization"] + [f"{ws_cf[f'{c}7'].value:,.1f}" for c in all_cols],
        ["Stock-Based Compensation"] + [f"{ws_cf[f'{c}8'].value:,.1f}" for c in all_cols],
        ["Operating Cash Flow (CFO)"] + [f"{ws_cf[f'{c}11'].value:,.1f}" for c in all_cols],
        ["CapEx (Buildings & Equipment)"] + [f"{ws_cf[f'{c}16'].value:,.1f}" for c in all_cols],
        ["Computer Software Development"] + [f"{ws_cf[f'{c}17'].value:,.1f}" for c in all_cols],
        ["Investing Cash Flow (CFI)"] + [f"{ws_cf[f'{c}19'].value:,.1f}" for c in all_cols],
        ["Financing Cash Flow (CFF)"] + [f"{ws_cf[f'{c}29'].value:,.1f}" for c in all_cols],
        ["Ending Cash & Central Bank Liquidity"] + [f"{ws_cf[f'{c}32'].value:,.0f}" for c in all_cols],
        ["Liquidity Tie-Out Check (= 0.00)"] + [f"{ws_cf[f'{c}33'].value:.2f}" for c in all_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + yr_hdrs, cf_rows,
        col_widths=[2.05] + [0.55] * 9, bold_rows={3, 6, 7, 8}, total_rows={9}, font_size=6.9,
        caption="Table A2 — Consolidated Cash Flow Statement & Liquidity Tie-Out (FY2023A–FY2031E)",
        source="FY2025 Form 10-K, Q3 2026 Form 10-Q, Cash Flow Statement Tab (Tie-Out Check = 0.00 across Bear/Base/Bull)."
    )

    # Appendix B: Clickable External SEC & Market Hyperlinks Only
    add_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY FILING REFERENCES")
    links = [
        ("Northern Trust Corporation FY2025 Form 10-K (filed 2026-02-24)", "https://www.sec.gov/Archives/edgar/data/73124/000007312426000016/ntrs-20251231.htm"),
        ("Northern Trust Corporation Q3 2026 Form 10-Q (filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/73124/000007312426000066/ntrs-20260930.htm"),
        ("Northern Trust Q3 2026 Earnings Release Form 8-K Exhibit 99.1 (filed 2026-10-21)", "https://www.sec.gov/Archives/edgar/data/73124/000007312426000063/q32026earningsreleaseex991.htm"),
        ("Northern Trust 2026 Definitive Proxy Statement DEF 14A (filed 2026-03-11)", "https://www.sec.gov/Archives/edgar/data/73124/000007312426000022/ntrs-20260311.htm"),
        ("Northern Trust Form 8-K: $2.0B Senior Notes Offering (filed 2026-11-10)", "https://www.sec.gov/Archives/edgar/data/73124/000119312526455429/d120704d8k.htm"),
        ("Northern Trust Corporation FY2024 Form 10-K (filed 2025-02-24)", "https://www.sec.gov/Archives/edgar/data/73124/000007312425000105/ntrs-20241231.htm"),
        ("SEC EDGAR XBRL Company Facts — Northern Trust (CIK 0000073124)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000073124.json"),
        ("Yahoo Finance Market Data (NTRS, Peer Equities, ^GSPC, XLF, ^TNX as of 2026-11-27)", "https://finance.yahoo.com/quote/NTRS"),
    ]
    for label, url in links:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Inches(0.2)
        rb = p.add_run("▪ ")
        rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disc_paras = [
        "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external client distribution, publication, or trade execution without formal supervisory review and sign-off.",
        "**Not Investment Advice / No Solicitation:** The analysis, financial projections, valuation estimates, and standardized rating (Buy / Hold / Sell) contained herein are provided solely for internal research and informational purposes. Nothing in this draft constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy or sell any security.",
        "**Methodology, Assumptions & Data Integrity:** All historical financial figures are sourced directly from Northern Trust Corporation's audited Form 10-K, Form 10-Q, Form DEF 14A, and Form 8-K filings via SEC EDGAR and cross-verified deterministically against live XBRL feeds. Forward projections (FY2026E Q4 stub through FY2031E), scenario parameters, and valuation weights are explicitly labeled [ASSUMPTION] and reflect analyst judgment subject to material uncertainty. Bank equity valuations rely exclusively on Cost of Equity (Ke = 10.56%) and exclude industrial EV/EBITDA and corporate WACC methodologies.",
        "**Rating Scale Definition:** BUY (>= +15% 12-month expected price return), HOLD (-10% to +15% 12-month expected price return), SELL (<= -10% 12-month expected price return).",
    ]
    for dp in disc_paras:
        add_rich_paragraph(doc, dp, font_size=8.6, space_after=4.0)

    sign_rows = [
        ["Lead Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT PENDING REVIEW"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Report Date: 2026-11-30"],
        ["Model & Verification Audit", "1,545 Live Formulas (0 Errors); validate_dcf: PASS; verify_coverage: 0 FAILs", "Market Close: 2026-11-27"],
    ]
    add_styled_table(doc, ["Review Role", "Sign-Off / Placeholder", "Audit Stamp"], sign_rows, col_widths=[2.0, 3.0, 2.0], font_size=8.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
    return OUT_DOCX


if __name__ == "__main__":
    build_report()
