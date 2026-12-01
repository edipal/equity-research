#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage DOCX Assembly Script
The Procter & Gamble Company (NYSE: PG) — Report Date: 2026-11-30

Reads:
  - PG_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice-cached)
  - PG_Research_Document_2026-11-30.md (Task 1 Company 101 verbatim prose)
  - PG_Valuation_Analysis_2026-11-30.md (Task 3 Valuation analysis)
  - thesis.md (Living thesis & catalyst tracker)
  - All 20 300-DPI PNG charts under research/companies/PG/reports/charts/

Outputs:
  - research/companies/PG/reports/PG_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
PG_DIR = REPO_ROOT / "research" / "companies" / "PG"
MODEL_PATH = PG_DIR / "models" / "PG_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = PG_DIR / "reports" / "PG_Research_Document_2026-11-30.md"
VAL_MD = PG_DIR / "reports" / "PG_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = PG_DIR / "reports" / "charts"
OUT_DOCX = PG_DIR / "reports" / "PG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_GREY_HEX = "F2F2F2"
HL_HEX = "BDD7EE"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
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
    for el in (rFonts, sz, color, u):
        rPr.append(el)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    hl.append(run)
    paragraph._p.append(hl)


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


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Convert inline markdown (**bold**, *italic*, `code`) into native Word runs with ZERO raw tokens."""
    # Strip markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Tokenize **bold**, *italic*, `code`
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("`") and tok.endswith("`"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = NAVY_RGB
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_heading_styled(doc, text: str, level: int = 1):
    h = doc.add_heading(text, level=level)
    h.paragraph_format.keep_with_next = True
    if level == 1:
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(4)
        for r in h.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(14)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
        # Bottom accent border under H1
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        h.paragraph_format.space_before = Pt(9)
        h.paragraph_format.space_after = Pt(3)
        for r in h.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.5)
            r.font.bold = True
            r.font.color.rgb = NAVY_RGB
    else:
        h.paragraph_format.space_before = Pt(6)
        h.paragraph_format.space_after = Pt(2)
        for r in h.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(10.5)
            r.font.bold = True
            r.font.color.rgb = DARK_RGB
    return h


def add_body_p(doc, text: str, space_after=4, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, marker="■", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(f"{marker} ")
    mr.font.name = "Calibri"
    mr.font.size = Pt(size)
    mr.font.bold = True
    mr.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths=None, highlight_rows: set[int] | None = None, font_size=8.0, right_align_from=1):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = HL_HEX if is_hl else (LIGHT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.85):
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(4)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse top-level ## sections from markdown."""
    sections: dict[str, list[str]] = {}
    cur = "_PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str], body_size=9.4):
    """Render markdown lines (###, ####, bullets, tables, paragraphs) cleanly to native Word elements."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            hl = set()
            for r_i, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if any(k in cells[0] for k in ("Total", "Consolidated", "Blended", "Probability-Weighted", "Peer Median", "Procter & Gamble")):
                    hl.add(r_i)
                data_rows.append(cells)
            add_styled_table(doc, headers, data_rows, highlight_rows=hl, font_size=7.8)
            continue
        if ln.startswith("### "):
            add_heading_styled(doc, ln[4:].strip(), level=2)
        elif ln.startswith("#### "):
            add_heading_styled(doc, ln[5:].strip(), level=3)
        elif ln.startswith("- ") or ln.startswith("* "):
            add_bullet_p(doc, ln[2:].strip(), marker="■", size=body_size - 0.1)
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), marker="•", size=body_size - 0.1)
        elif ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)
            add_formatted_runs(p, ln[1:-1], base_size=8.2, base_color=GREY_RGB)
            for r in p.runs:
                r.italic = True
        else:
            add_body_p(doc, ln, space_after=4, size=body_size)
        i += 1


def fmt_c(v, dec=0):
    if v is None:
        return "-"
    if v < 0:
        return f"(${abs(v):,.{dec}f})"
    return f"${v:,.{dec}f}"


def fmt_p(v, dec=1):
    if v is None:
        return "-"
    return f"{v*100:.{dec}f}%"


def fmt_x(v, dec=1):
    if isinstance(v, str):
        return v
    if v is None:
        return "-"
    return f"{v:.{dec}f}x"


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page setup (Letter, 0.7" margins -> 7.1" usable width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.70)
    sec.right_margin = Inches(0.70)
    sec.different_first_page_header_footer = True

    # Running Header (pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("THE PROCTER & GAMBLE COMPANY (NYSE: PG)  |  INITIATING COVERAGE (DRAFT — FOR INTERNAL REVIEW ONLY)")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = GREY_RGB

    # Running Footer (pages 2+) with PAGE of NUMPAGES fields
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(8.0)
    fr1.font.color.rgb = GREY_RGB
    add_field(ftr.add_run(), "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(8.0)
    fr2.font.color.rgb = GREY_RGB
    add_field(ftr.add_run(), "NUMPAGES")

    # First Page Footer
    fp_ftr = sec.first_page_footer.paragraphs[0]
    fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp_r = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Report Date: 2026-11-30")
    fp_r.font.name = "Calibri"
    fp_r.font.size = Pt(7.8)
    fp_r.font.italic = True
    fp_r.font.color.rgb = RED_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_cell = b_tbl.rows[0].cells[0]
    shade_cell(b_cell, "FCE4D6")
    set_cell_margins(b_cell, top=35, bottom=35, left=80, right=80)
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.2)
    br.font.bold = True
    br.font.color.rgb = RED_RGB

    # Header Banner Table (Left: INITIATING COVERAGE + PG, Right: Rating Box)
    h_tbl = doc.add_table(rows=1, cols=2)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = h_tbl.rows[0].cells[0], h_tbl.rows[0].cells[1]
    c_left.width = Inches(4.7)
    c_right.width = Inches(2.4)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, HL_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=60, bottom=60, left=80, right=80)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(2)
    lr1 = lp1.add_run("INITIATING COVERAGE  |  CONSUMER STAPLES / HOUSEHOLD & PERSONAL CARE")
    lr1.font.name = "Calibri"
    lr1.font.size = Pt(8.5)
    lr1.font.bold = True
    lr1.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_before = Pt(0)
    lp2.paragraph_format.space_after = Pt(2)
    lr2 = lp2.add_run("The Procter & Gamble Company (NYSE: PG)")
    lr2.font.name = "Calibri"
    lr2.font.size = Pt(16)
    lr2.font.bold = True
    lr2.font.color.rgb = WHITE_RGB

    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_before = Pt(0)
    lp3.paragraph_format.space_after = Pt(0)
    lr3 = lp3.add_run("Best-in-Class Compounder Priced for Perfection Amid 4.94% Rates & FY27 Cost Wall\nReport Date: November 30, 2026  |  Market Close: November 27, 2026  |  CIK: 0000080424")
    lr3.font.name = "Calibri"
    lr3.font.size = Pt(8.5)
    lr3.font.color.rgb = WHITE_RGB

    rp1 = c_right.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(1)
    rr1 = rp1.add_run(f"RATING: {ws_val['C13'].value.upper()}")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(14)
    rr1.font.bold = True
    rr1.font.color.rgb = NAVY_RGB

    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_before = Pt(0)
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run(
        f"12M Target Price: ${ws_val['C9'].value:.2f}\n"
        f"Current Price: ${ws_val['C6'].value:.2f}\n"
        f"Price Return: {ws_val['C10'].value*100:+.2f}%  |  Yield: {ws_val['C11'].value*100:.2f}%\n"
        f"Total Return: {ws_val['C12'].value*100:+.2f}%"
    )
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(8.8)
    rr2.font.bold = True
    rr2.font.color.rgb = DARK_RGB

    # Key Market & Valuation Strip
    strip_headers = ["52W Range", "Diluted Mkt Cap", "Pro Forma EV", "FY27E Core P/E", "FY27E EV/EBITDA", "WACC / Term g", "Bear / Bull"]
    strip_vals = [[
        "$137.62 – $174.56",
        f"${ws_dcf['C13'].value/1000:.1f}B",
        f"${ws_dcf['C18'].value/1000:.1f}B",
        f"{ws_comp['P20'].value:.1f}x",
        f"{ws_comp['O20'].value:.1f}x",
        f"{ws_wacc['C30'].value*100:.2f}% / {ws_dcf['C38'].value*100:.2f}%",
        f"${ws_val['E29'].value:.0f} / ${ws_val['E31'].value:.0f}",
    ]]
    add_styled_table(doc, strip_headers, strip_vals, font_size=8.0, right_align_from=0)

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiate at Hold with $160.00 Target Price (-7.44% Price Return; -4.92% Total Return):** Trading at $172.86 (99% of its 52-week high), 24.9x FY2027E Core EPS ($6.94), and 18.3x FY2027E EBITDA vs. peer medians of 21.2x and 15.0x, PG offers minimal margin of safety against a 4.94% 10-Year US Treasury yield (-242 bps dividend yield spread). Our 50/25/25 blended Perpetuity DCF ($157.71) + Comps ($160.14 EV/EBITDA; $163.06 P/E) valuation derives $159.65 ($160.00 rounded).",
        "**Volume Inflection & Strategic $3.9B Thorne Expansion (Closed Oct 1, 2026):** Q1 FY2027 organic sales accelerated to +4.0% (+2.4% volume, +1.1% mix, +0.4% price) under new Chairman/CEO Shailesh Jejurikar, led by Beauty (+5.4%) and Fabric & Home Care (+4.8%). Adding Thorne elevates Health Care's growth profile and lifts FY2027 all-in revenue growth to +4.0% ($90.6B).",
        "**FY2027 Cost Wall Caps Near-Term EPS Upside Before FY2028–FY2031 Margin Expansion:** Management faces a $1.9B ($0.79/sh) after-tax FY2027 drag ($1.4B commodities/energy/transport, $300M net interest, $150M non-op, $50M FX), constraining FY2027 Core EPS growth to +0.7% ($6.94 vs. $6.89–$7.11 guide). Supply Chain 3.0 productivity ($1.5B–$2.0B/yr) and restructuring completion expand Base Case EBIT margins from 22.7% (FY26A) to 25.7% by FY31E [ASSUMPTION].",
        "**70-Year Dividend King & Negative Working Capital Cash Machine:** Structural negative NWC (-$11.1B; 137-day DPO via $6.2B SCF program) sustains 95%+ FCF productivity ($16.2B FY27E FCF → $21.2B FY31E FCF), funding >$10B annual dividends and $5B–$7B annual buybacks. We await a pullback toward ~$140 or 10Y Treasury yields below 4.25% for a Buy entry.",
    ]
    for b in p1_bullets:
        p = add_bullet_p(doc, b, marker="■", size=8.0)
        p.paragraph_format.space_before = Pt(0.5)
        p.paragraph_format.space_after = Pt(1.8)
        p.paragraph_format.line_spacing = 1.05

    # Page 1 Figure 1 (compact 4.20" width so full Financial Summary Table fits cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: PG 24-Month Share Price Performance vs. S&P 500 & Consumer Staples ETF (XLP)",
              "Yahoo Finance (2024-11-27 to 2026-11-27); Equity Research Target Price [ASSUMPTION].", width_in=4.15)

    # Page 1 Financial Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 6, 8, 9]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_c(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Net Sales Growth (%)"] + [fmt_p(ws_is.cell(7, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_p(ws_is.cell(10, c).value) for c in p1_cols],
        ["Operating Income — EBIT ($M)"] + [fmt_c(ws_is.cell(14, c).value) for c in p1_cols],
        ["  Operating Margin (%)"] + [fmt_p(ws_is.cell(15, c).value) for c in p1_cols],
        ["EBITDA ($M, SBC Expensed)"] + [fmt_c(ws_is.cell(36, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_c(ws_is.cell(31, c).value, 2) for c in p1_cols],
        ["Non-GAAP Core EPS ($)"] + [fmt_c(ws_is.cell(32, c).value, 2) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_c(ws_cf.cell(36, c).value) for c in p1_cols],
        ["Implied Core P/E (at $172.86)"] + [f"{172.86 / ws_is.cell(32, c).value:.1f}x" for c in p1_cols],
    ]
    tbl_p1 = add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 6, 8}, font_size=7.2)
    for row in tbl_p1.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(6)
    add_field(toc_p.add_run(), 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "*Note: Table of Contents updates automatically upon LibreOffice / Word pagination. Structured section guide below for rapid analyst navigation:*", size=8.5)
    toc_guide = [
        ["Section 1", "Investment Thesis, Catalysts & Risk Summary", "Executive thesis pillars, disconfirming evidence, catalysts & 12-risk framework"],
        ["Section 2", "Company 101: Overview, History, Management & Segments", "Verbatim primary-sourced business profile, leadership bios, 5 segments & GTM"],
        ["Section 3", "Industry Landscape, Competition & Market Opportunity", "Global HPC/VMS structure, 8 public peers, moat assessment & ~$800B TAM"],
        ["Section 4", "Financial Performance, 5-Year Projections & Scenarios", "FY22A–FY31E IS/CF/BS tables, segment & geo builds, Supply Chain 3.0 & Bear/Base/Bull"],
        ["Section 5", "Valuation Analysis: WACC, DCF, Sensitivities & Comps", "Gross-cap 7.44% WACC, mid-year DCF, 5×5 heatmap, 8-peer comps & Football Field"],
        ["Appendix A", "Extended Balance Sheet, Working Capital & Debt Maturity Detail", "Full 10-year historical/projected Balance Sheet, SCF working capital & Note 10 ladder"],
        ["Appendix B", "Data Sources & Primary SEC References", "Clickable hyperlinks to FY24–FY26 10-Ks, Q1 FY27 10-Q/8-K, 2026 DEF 14A & market feeds"],
        ["Appendix C", "Disclosures & Important Disclaimers (MANDATORY)", "Draft status notice, [ASSUMPTION] methodology & analyst supervisory sign-off block"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Coverage"], toc_guide, font_size=8.2, right_align_from=3)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. INVESTMENT THESIS, CATALYSTS & RISK SUMMARY", level=1)
    add_body_p(doc, (
        "We initiate coverage of **The Procter & Gamble Company (NYSE: PG)** with a **Hold** rating and a **12-month Target Price of $160.00** "
        "(raw blended value **$159.65**), implying **-7.44%** price return (**-4.92%** total return including the **2.52%** indicated dividend yield of $4.35/share annualized) "
        "from the November 27, 2026 closing price of **$172.86**. P&G operates the premier wide-moat franchise in global household and personal care—backed by 20+ billion-dollar daily-use brands, "
        "a 70-year Dividend King record, -$11.1 billion in structural negative working capital, and renewed Q1 FY2027 volume momentum (+4.0% organic sales; +2.4% volume). "
        "Yet with shares trading at 99.0% of their 52-week high ($174.56), **18.3x FY2027E EV/EBITDA**, and **24.9x FY2027E Core EPS ($6.94)** against a **4.94% 10-Year U.S. Treasury yield**, "
        "valuation leaves no margin of safety against management's guided **$1.9 billion ($0.79/sh) FY2027 after-tax cost, interest, and FX headwind**."
    ))

    add_heading_styled(doc, "1.1 Four Core Investment Pillars", level=2)
    pillars = [
        "**Pillar 1 — Volume-Led Organic Growth Inflection Under New Chairman/CEO Shailesh Jejurikar:** After flat organic volumes in FY2026 (+1.0% organic sales driven purely by pricing), Q1 FY2027 re-accelerated to **+4.0% organic sales** (+2.4% organic volume, +1.1% favorable mix, +0.4% pricing; Q1 FY2027 8-K filed 2026-10-22), led by Beauty (+5.4% organic) and Fabric & Home Care (+4.8% organic). Elevated brand-building investment (**$10.2B** advertising in FY2026, 11.7% of net sales) is successfully driving category consumption and household penetration.",
        "**Pillar 2 — Supply Chain 3.0 & Productivity Funding Reinvestment Through the FY2027 Cost Wall:** Management faces a steep **$1.4B after-tax commodity/energy/transport headwind** in FY2027 (plus $300M net interest, $150M lower non-operating income, and $50M FX = $0.79/sh drag). However, P&G's gross productivity engine delivered **250 bps** of Core operating margin savings in Q1 FY2027 (and 460 bps in Q4 FY2026), while its $1.0B–$1.6B Focused Portfolio & Productivity restructuring concludes in FY2027—positioning GAAP EBIT margins to expand from **22.7% in FY2026A to 25.7% by FY2031E** [ASSUMPTION].",
        "**Pillar 3 — Strategic Wellness Expansion via $3.9B Thorne Acquisition (Closed October 1, 2026):** Completing the all-cash acquisition of **Thorne** on Day 1 of Q2 FY2027 expands Personal Health Care into practitioner-endorsed, high-growth North American vitamins, minerals, and supplements (VMS), adding +100 bps to FY2027 all-in sales guidance (updated to +2%–4%) and accelerating Health Care segment revenue growth to +8.5% in FY2027E and +6.8% in FY2028E [ASSUMPTION].",
        "**Pillar 4 — Negative Working Capital Cash Machine & 70-Year Dividend King Discipline:** Supported by **$6.2B** in confirmed Supply Chain Finance (SCF) payables (137-day DPO; FY2026 10-K Note 14), P&G converts ~95%–100% of net earnings into free cash flow ($15.1B in FY2026A → $16.2B in FY2027E → $21.2B by FY2031E [ASSUMPTION]), returning >$15B annually via dividends (>$10B) and share repurchases ($5B–$7B).",
    ]
    for pl in pillars:
        add_bullet_p(doc, pl)

    add_heading_styled(doc, "1.2 Disconfirming Evidence & Why Hold (Not Buy)", level=2)
    add_body_p(doc, (
        "Analytical objectivity requires confronting why a world-class franchise does not equate to an attractive entry price at **$172.86**. First, at a **4.94% 10-Year Treasury yield**, "
        "P&G's **2.52% dividend yield** sits at a **-242 bps negative yield spread** to risk-free sovereign bonds, lifting our CAPM WACC to **7.44%** even with a low defensive Blume beta of 0.56. "
        "At 7.44% WACC and 2.75% terminal growth, intrinsic Perpetuity DCF value is **$157.71 (-8.8%)**. Second, P&G trades at a **+3.3x EV/EBITDA** and **+3.7x Forward P/E** premium to its 8-company staples peer median "
        "despite guiding to just **0%–3% Core EPS growth** in FY2027. Third, negative pricing surfaced in Q1 FY2027 in Baby, Feminine & Family Care (**-1.2%**) and Fabric & Home Care (**-0.3%**) due to North American promotional investments, "
        "while **Kimberly-Clark's 2026 acquisition of Kenvue** creates a newly scaled ~$33B direct rival across four overlapping categories."
    ))

    # =========================================================================
    # SECTIONS 2 & 3: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT)
    # =========================================================================
    doc.add_page_break()
    res_sections = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    add_heading_styled(doc, "2. COMPANY 101: BUSINESS, HISTORY, MANAGEMENT & PRODUCTS", level=1)
    for sec_key, sub_title in [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview"),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution"),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance"),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Segments & Innovation Engine"),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Channels & Go-to-Market"),
    ]:
        add_heading_styled(doc, sub_title, level=2)
        render_md_lines(doc, res_sections.get(sec_key, []))
        if sec_key == "4. PRODUCTS & SERVICES":
            add_chart(doc, "chart_05_q1fy27_organic_growth_drivers.png",
                      "Figure 5: Q1 FY2027 Organic Sales Growth Decomposition by Segment (Volume + Price + Mix)",
                      "PG Q1 FY2027 Form 8-K (Exhibit 99.1, filed 2026-10-22).")
            add_chart(doc, "chart_06_segment_profitability_margins.png",
                      "Figure 6: FY2026 Reportable Segment Scale vs. EBT & Net Earnings Margins",
                      "PG FY2026 Form 10-K (Note 2 — Segment Information, filed 2026-08-04).")

    doc.add_page_break()
    add_heading_styled(doc, "3. INDUSTRY LANDSCAPE, COMPETITION, TAM & RISKS", level=1)
    for sec_key, sub_title in [
        ("6. INDUSTRY OVERVIEW", "3.1 Industry Overview & Macro Cycle"),
        ("7. COMPETITIVE LANDSCAPE", "3.2 Competitive Landscape & Economic Moat"),
        ("8. MARKET OPPORTUNITY (TAM)", "3.3 Total Addressable Market (TAM) & Secular Runway"),
        ("9. RISK ASSESSMENT", "3.4 Comprehensive Risk Assessment (12 Material Risks)"),
    ]:
        add_heading_styled(doc, sub_title, level=2)
        render_md_lines(doc, res_sections.get(sec_key, []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. FINANCIAL PERFORMANCE, 5-YEAR PROJECTIONS & SCENARIOS", level=1)

    add_heading_styled(doc, "4.1 Historical Performance & Top-Line Architecture (FY2022A–FY2031E)", level=2)
    add_body_p(doc, (
        "Between FY2022A and FY2026A, P&G expanded consolidated net sales from **$80,187 million to $87,032 million** (+2.1% 4-year CAGR, including FX headwinds in FY2023–FY2025 and a +2.0% FX tailwind in FY2026), "
        "reaching **$87,922 million** on an LTM basis through Q1 FY2027 (+4.0% YoY in Q1 FY2027). Over our explicit 5-year Base Case horizon (**FY2027E–FY2031E**), we project consolidated net sales to grow at a **3.64% CAGR** "
        "from **$87,032 million to $104,045 million** [ASSUMPTION], driven by: (1) **+4.0% all-in FY2027E growth ($90,552M)** at the upper end of management's +2%–4% guidance, reflecting Q1's +4.0% organic start and nine months of **Thorne** revenue (~$750M contribution in Health Care [ASSUMPTION]); "
        "(2) **+4.0% FY2028E growth ($94,204M)** capturing the full-year Thorne lap and stabilizing Greater China demand; and (3) gradual normalization toward P&G's long-term **+3.2%–3.6% sustainable volume + mix + modest pricing algorithm** in FY2029E–FY2031E."
    ))

    # Segment Revenue Table (FY24A, FY25A, FY26A, LTM, FY27E..FY31E)
    cols_9 = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    hdr_9 = ["Segment Net Sales ($M)"] + [ws_rev.cell(4, c).value.replace("FY20", "FY").replace("LTM Q1FY27", "LTM Q1") for c in cols_9]
    seg_tbl_rows = []
    for r in range(6, 13):
        lbl = ws_rev.cell(r, 1).value
        seg_tbl_rows.append([lbl] + [fmt_c(ws_rev.cell(r, c).value) for c in cols_9])
    seg_tbl_rows.append(["YoY Net Sales Growth (%)"] + [fmt_p(ws_rev.cell(13, c).value) for c in cols_9])
    add_styled_table(doc, hdr_9, seg_tbl_rows, highlight_rows={6}, font_size=7.2)

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2: Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K; PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Revenue by Reportable Segment — Stacked Area (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K (Note 2); PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Revenue by Geography — United States vs. International (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K (Note 2); PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_heading_styled(doc, "4.2 Margin Productivity, Supply Chain 3.0 & Income Statement Projections", level=2)
    add_body_p(doc, (
        "P&G's GAAP gross margin expanded sharply from 47.4% in FY2022A to 51.4% in FY2024A as pandemic-era commodity spikes receded, before moderating to **50.2% in FY2026A** (-100 bps YoY due to -120 bps unfavorable mix, -70 bps product/packaging reinvestment, -60 bps restructuring, and -30 bps net tariffs, partially offset by +180 bps manufacturing productivity; FY2026 10-K Item 7) "
        "and **49.8% in Q1 FY2027** (-160 bps YoY on -140 bps commodity inflation). In our Base Case [ASSUMPTION], FY2027E gross margin holds roughly flat at **50.3%** as second-half Supply Chain 3.0 productivity and high-margin Thorne mix offset the $1.4B after-tax commodity wall, then expands progressively to **52.1% by FY2031E**. "
        "Simultaneously, SG&A leverages from **27.5% in FY2026A** (elevated by restructuring and +80 bps marketing step-up to $10.2B advertising) down to **26.4% by FY2031E** as the 7,000-role non-manufacturing restructuring completes while sustaining ~$10.4B–$12.0B/yr in brand-building advertising and ~2.4% R&D intensity. "
        "Accordingly, **GAAP Operating Margin expands +300 bps from 22.7% (FY2026A) to 25.7% (FY2031E)**, driving GAAP Diluted EPS from **$6.62 in FY2026A** to **$6.79 in FY2027E** (+2.6% YoY; Core EPS **$6.94**, squarely within management's $6.89–$7.11 guidance) and **$9.01 by FY2031E** (+6.4% 5-year GAAP EPS CAGR)."
    ))

    # Full Income Statement Table (FY24A..FY31E)
    is_hdr = ["Income Statement ($M, except EPS)"] + [ws_is.cell(4, c).value.replace("FY20", "FY").replace("LTM Q1FY27", "LTM Q1") for c in cols_9]
    is_rows_spec = [
        (6, "Net Sales", "c"), (8, "Cost of Products Sold", "c"), (9, "Gross Profit", "c"), (10, "  Gross Margin (%)", "p"),
        (11, "SG&A Expense", "c"), (12, "  SG&A % of Sales", "p"), (13, "Intangible Impairment", "c"),
        (14, "Operating Income (EBIT)", "c"), (15, "  Operating Margin (%)", "p"),
        (16, "Interest Expense", "c"), (17, "Interest Income", "c"), (18, "Other Non-Op Inc/(Exp)", "c"),
        (19, "Pre-Tax Income (EBT)", "c"), (20, "Income Taxes", "c"), (21, "  Effective Tax Rate (%)", "p"),
        (24, "Net Earnings Attr. to P&G", "c"), (36, "EBITDA (SBC Expensed)", "c"), (37, "  EBITDA Margin (%)", "p"),
        (29, "Diluted Shares (M)", "n"), (31, "GAAP Diluted EPS ($)", "d"), (32, "Core Diluted EPS ($)", "d"),
    ]
    is_tbl_rows = []
    for r, lbl, kind in is_rows_spec:
        vals = []
        for c in cols_9:
            v = ws_is.cell(r, c).value
            if kind == "c": vals.append(fmt_c(v))
            elif kind == "p": vals.append(fmt_p(v))
            elif kind == "d": vals.append(fmt_c(v, 2))
            else: vals.append(f"{v:,.1f}" if v is not None else "-")
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdr, is_tbl_rows, highlight_rows={0, 2, 7, 15, 16, 19}, font_size=7.0)

    add_chart(doc, "chart_07_gross_margin_progression.png",
              "Figure 7: Gross Profit ($B) & GAAP Gross Margin Progression (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K; PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_08_ebit_ebitda_margins.png",
              "Figure 8: GAAP Operating (EBIT), EBITDA & Net Profit Margin Progression (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K; PG_Financial_Model_2026-11-30.xlsx (SBC strictly expensed) [ASSUMPTION].")
    add_chart(doc, "chart_09_sga_advertising_rd_intensity.png",
              "Figure 9: Brand-Building Reinvestment — SG&A, Advertising & R&D Intensity (% of Sales)",
              "PG FY2024–FY2026 Form 10-K (Note 1 & XBRL); PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_trajectory_gaap_core.png",
              "Figure 10: GAAP Diluted EPS vs. Non-GAAP Core EPS Trajectory (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K & 8-K Reconciliations; PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_heading_styled(doc, "4.3 Cash Flow Generation, Negative Working Capital & Capital Returns", level=2)
    add_body_p(doc, (
        "Cash conversion is P&G's crowning structural strength. Operating cash flow reached **$19,556 million** in FY2026A (**$19,915 million** LTM Q1 FY2027), translating into **$15,147 million** of levered free cash flow (100% adjusted FCF productivity). "
        "Underpinned by P&G's -$11.1 billion negative net operating working capital (~25.5-day DSO, ~68-day DIO declining toward 66 days under Supply Chain 3.0, and ~137-day DPO supported by $6.2B of confirmed Supply Chain Finance payables; FY2026 10-K Note 14), "
        "we project levered FCF to grow steadily from **$16,196 million in FY2027E** (CapEx at 5.0% of sales, midpoint of management's 4.5%–5.5% guidance) to **$21,177 million by FY2031E** (CapEx moderating to 4.2% of sales post-Supply Chain 3.0 buildout; 96%+ FCF productivity [ASSUMPTION]). "
        "In FY2027E, P&G funds the **$3,900 million all-cash Thorne acquisition** through a combination of ~$2.5B net long-term debt issuance, short-term commercial paper, and internal cash flow—keeping Net Debt / EBITDA conservative at **~1.1x–1.2x** while funding **>$10.5B in annual dividends** and **$5.0B–$7.0B in annual share repurchases** (reducing diluted shares by ~0.8%–1.2%/yr)."
    ))

    # Cash Flow Summary Table
    cf_hdr = ["Cash Flow & Capital Return ($M)"] + [ws_cf.cell(4, c).value.replace("FY20", "FY").replace("LTM Q1FY27", "LTM Q1") for c in cols_9]
    cf_spec = [
        (6, "Net Earnings (Consolidated)", "c"), (7, "Depreciation & Amortization", "c"), (8, "Share-Based Compensation", "c"),
        (11, "Change in Operating Working Capital", "c"), (13, "Cash from Operations (CFO)", "c"),
        (16, "Capital Expenditures (CapEx)", "c"), (17, "Acquisitions (incl. Thorne -$3.9B)", "c"), (19, "Cash from Investing (CFI)", "c"),
        (21, "Dividends Paid to Shareholders", "c"), (25, "Share Repurchases (Buybacks)", "c"), (28, "Cash from Financing (CFF)", "c"),
        (31, "Ending Cash & Equivalents", "c"), (36, "Levered Free Cash Flow (FCF)", "c"), (38, "  FCF Productivity (%)", "p"),
    ]
    cf_tbl_rows = [[lbl] + [fmt_c(ws_cf.cell(r, c).value) if k == "c" else fmt_p(ws_cf.cell(r, c).value) for c in cols_9] for r, lbl, k in cf_spec]
    add_styled_table(doc, cf_hdr, cf_tbl_rows, highlight_rows={4, 7, 10, 11, 12}, font_size=7.0)

    add_chart(doc, "chart_11_fcf_and_productivity.png",
              "Figure 11: Operating Cash Flow, CapEx, Levered FCF & FCF Productivity (FY2022A–FY2031E)",
              "PG FY2024–FY2026 Form 10-K; PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_return_machine.png",
              "Figure 12: Capital Return Machine — Dividends, Share Repurchases & Diluted Share Count",
              "PG FY2024–FY2026 Form 10-K & Q1 FY2027 8-K Guidance; PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_13_working_capital_cycle.png",
              "Figure 13: Structural Negative Working Capital Flywheel — DSO, DIO, DPO & Cash Conversion Cycle",
              "PG FY2024–FY2026 Form 10-K (Note 14 SCF); PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_schedule.png",
              "Figure 14: Long-Term Debt Maturity Ladder (FY26 10-K Note 10) & Leverage Profile",
              "PG FY2026 Form 10-K (Note 10); PG_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_heading_styled(doc, "4.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, (
        "Our integrated workbook links every operating statement and DCF output to a single `Case` toggle (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull), guaranteeing full accounting integrity (zero balance-sheet imbalance across all three cases). "
        "In the **Bull Case ($187.66 blended target; +8.6% price upside)**, commodity deflation, a Greater China SK-II recovery, and accelerated Thorne retail distribution drive a **4.88% 5-year revenue CAGR** and **28.0% FY2031E EBIT margins**. "
        "In the **Bear Case ($131.06 blended target; -24.2% downside)**, persistent raw-material inflation, private-label trade-down in Family/Baby Care, and heightened KMB–Kenvue promotional intensity hold revenue growth to a **1.88% CAGR** and compress FY2031E EBIT margins to **23.3%**. "
        "Weighting Bear (25%), Base (55%), and Bull (20%) produces a probability-weighted expected value of **$158.11** (-8.5% vs. $172.86), reinforcing our **Hold** stance."
    ))
    add_chart(doc, "chart_15_scenarios_comparison.png",
              "Figure 15: Bear / Base / Bull 5-Year Revenue Trajectories & Implied Blended Share Prices",
              "PG_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs [ASSUMPTION]).")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (FROM TASK 3 MD + EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    val_sections = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    for sec_key, sub_title in [
        ("1. EXECUTIVE VALUATION SUMMARY", "5.1 Executive Valuation Summary & Methodology Weighting"),
        ("2. CAPITAL STRUCTURE, DILUTED SHARES & PRO FORMA THORNE BRIDGE", "5.2 Capital Structure, ESOP If-Converted Shares & Pro Forma Thorne Bridge"),
        ("3. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", "5.3 Weighted Average Cost of Capital (7.44% WACC)"),
        ("4. DISCOUNTED CASH FLOW (DCF) ANALYSIS", "5.4 Discounted Cash Flow (DCF) & Live 5×5 Sensitivity Analysis"),
        ("5. COMPARABLE COMPANY ANALYSIS", "5.5 Comparable Company Analysis (8 Institutional Staples Peers)"),
        ("6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK", "5.6 Probability-Weighted Scenario Cross-Check"),
        ("7. KEY CATALYSTS & VALUATION RISKS", "5.7 Catalysts & Rating Upgrade / Downgrade Triggers"),
    ]:
        add_heading_styled(doc, sub_title, level=2)
        render_md_lines(doc, val_sections.get(sec_key, []))
        if sec_key == "4. DISCOUNTED CASH FLOW (DCF) ANALYSIS":
            add_chart(doc, "chart_16_dcf_value_bridge_waterfall.png",
                      "Figure 16: Perpetuity DCF Enterprise-to-Equity Value Bridge Waterfall (WACC 7.44%, g 2.75%)",
                      "PG_Financial_Model_2026-11-30.xlsx (DCF tab); 2,412.9M fully diluted shares.")
            add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
                      "Figure 17: Live 5×5 DCF Sensitivity Heatmap — Implied Share Price ($/sh) across WACC & Terminal g",
                      "PG_Financial_Model_2026-11-30.xlsx (DCF live SUMPRODUCT sensitivity matrix [ASSUMPTION]).", width_in=5.55)
        elif sec_key == "5. COMPARABLE COMPANY ANALYSIS":
            add_chart(doc, "chart_30_peer_margin_vs_multiple_scatter.png",
                      "Figure 18: Peer Operating Margin vs. NTM EV/EBITDA Valuation Scatter (Bubble = Market Cap)",
                      "Yahoo Finance (2026-11-27 close); PG_Financial_Model_2026-11-30.xlsx (Comparable Companies).")
            add_chart(doc, "chart_31_peer_multiples_comparison.png",
                      "Figure 19: Comparable Company Trading Multiples Benchmark (NTM EV/EBITDA & Forward P/E)",
                      "Yahoo Finance (2026-11-27 close); UL EUR financials converted at 1.0919 EUR/USD.")
        elif sec_key == "6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK":
            add_chart(doc, "chart_32_valuation_football_field.png",
                      "Figure 20: Valuation Football Field — Multi-Methodology Implied Share Price Summary",
                      "PG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab [ASSUMPTION]); Spot as of 2026-11-27.")

    # =========================================================================
    # APPENDIX A: EXTENDED BALANCE SHEET SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: EXTENDED BALANCE SHEET & CREDIT METRICS", level=1)
    bs_hdr = ["Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace("FY20", "FY").replace("LTM Q1FY27", "Q1FY27") for c in cols_9]
    bs_spec = [
        (7, "Cash & Cash Equivalents", "c"), (8, "Accounts Receivable", "c"), (9, "Inventories", "c"),
        (11, "Total Current Assets", "c"), (12, "PP&E, Net", "c"), (13, "Goodwill", "c"), (14, "Trademarks & Intangibles", "c"),
        (16, "TOTAL ASSETS", "c"), (19, "Accounts Payable (incl. SCF)", "c"), (21, "Short-Term Debt", "c"),
        (22, "Total Current Liabilities", "c"), (23, "Long-Term Debt", "c"), (26, "TOTAL LIABILITIES", "c"),
        (29, "Convertible Class A Preferred", "c"), (34, "Treasury Stock", "c"), (35, "Retained Earnings", "c"),
        (37, "TOTAL SHAREHOLDERS' EQUITY", "c"), (39, "Balance Check (Must = $0)", "d"),
        (48, "Total Gross Debt", "c"), (49, "Net Debt", "c"), (51, "Net Debt / EBITDA (x)", "x"),
    ]
    bs_tbl_rows = []
    for r, lbl, k in bs_spec:
        vals = []
        for c in cols_9:
            v = ws_bs.cell(r, c).value
            if k == "c": vals.append(fmt_c(v))
            elif k == "d": vals.append(fmt_c(v, 2))
            else: vals.append(fmt_x(v))
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdr, bs_tbl_rows, highlight_rows={7, 12, 16, 17, 19}, font_size=6.9)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & PRIMARY SEC REFERENCES", level=1)
    sources_list = [
        ("The Procter & Gamble Company — FY2026 Form 10-K (Year Ended June 30, 2026; filed 2026-08-04)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042426000103/pg-20260630.htm"),
        ("The Procter & Gamble Company — Q1 FY2027 Form 10-Q (Quarter Ended September 30, 2026; filed 2026-10-22)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042426000256/pg-20260930.htm"),
        ("The Procter & Gamble Company — Q1 FY2027 Earnings Release (Form 8-K Exhibit 99.1; filed 2026-10-22)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042426000250/fy2627q1jas8-kexhibit991.htm"),
        ("The Procter & Gamble Company — 2026 Definitive Proxy Statement (Form DEF 14A; filed 2026-08-28)",
         "https://www.sec.gov/Archives/edgar/data/80424/000119312526372211/pg-20260826.htm"),
        ("The Procter & Gamble Company — FY2026 Q4 & Full-Year Earnings Release (Form 8-K Exhibit 99.1; filed 2026-07-29)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042426000093/fy2526q4amj8-kexhibit991.htm"),
        ("The Procter & Gamble Company — Chairman Appointment & Jon Moeller Retirement (Form 8-K Item 5.02; filed 2026-07-29)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042426000094/moellerpressrelease.htm"),
        ("The Procter & Gamble Company — FY2025 Form 10-K (filed 2025-08-04)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042425000076/pg-20250630.htm"),
        ("The Procter & Gamble Company — FY2024 Form 10-K (filed 2024-08-05)",
         "https://www.sec.gov/Archives/edgar/data/80424/000008042424000083/pg-20240630.htm"),
        ("SEC EDGAR XBRL CompanyFacts JSON API (CIK 0000080424; accessed 2026-11-30)",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0000080424.json"),
        ("Yahoo Finance Market Data & Peer Multiples (PG, CL, KMB, CHD, CLX, UL, EL, KO, PEP, ^TNX, ^GSPC, EURUSD=X; close 2026-11-27)",
         "https://finance.yahoo.com/quote/PG"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        mr = p.add_run("• ")
        mr.font.name = "Calibri"
        mr.font.size = Pt(9.0)
        mr.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has been prepared as an internal institutional equity research draft and may not be distributed externally, published, or relied upon as a final recommendation prior to human analyst verification and supervisory compliance sign-off.",
        "**No Personalized Investment Advice or Solicitation:** Nothing contained herein constitutes an offer to sell, a solicitation of an offer to buy, or personalized investment, legal, or tax advice regarding any security of The Procter & Gamble Company (NYSE: PG) or any comparable issuer mentioned. Investors should independently evaluate suitability, risk tolerance, and financial objectives with qualified advisors.",
        "**Methodology, Estimates & Data Provenance:** All historical financial figures are extracted directly from primary SEC EDGAR filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified via automated deterministic reconciliation (`verify_coverage.py`). All forward projections, scenario parameters, WACC inputs, and target multiple bands represent analyst estimates explicitly tagged `[ASSUMPTION]` and are subject to substantial macroeconomic, commodity, foreign-exchange, competitive, and execution uncertainties. Any undisclosed metrics are explicitly labeled `[UNSOURCED]`.",
        "**Rating Scale Definition:** Standardized 12-month expected price return thresholds: **Buy** (`>= +15.0%`), **Hold** (`-10.0%` to `+15.0%`), **Sell** (`<= -10.0%`).",
        "**Conflicts & Holdings Disclosure:** No analyst compensation is tied to specific investment banking transactions or recommendations. Position disclosures remain pending supervisory review.",
    ]
    for d in disclosures:
        add_bullet_p(doc, d, marker="■", size=8.6)

    sign_tbl = [
        ["Lead Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]"],
        ["Compliance / Publication Status", "DRAFT — NOT APPROVED FOR EXTERNAL DISTRIBUTION"],
        ["Report Date / Valuation Close", "2026-11-30  |  Market Data As-Of: 2026-11-27"],
    ]
    add_styled_table(doc, ["Review Sign-Off Field", "Status"], sign_tbl, font_size=8.4, right_align_from=2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
