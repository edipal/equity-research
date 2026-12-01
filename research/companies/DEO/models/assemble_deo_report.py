#!/usr/bin/env python3
"""Programmatically assemble institutional Initiating Coverage DOCX report for Diageo plc (NYSE: DEO).

Reads live cached values from LibreOffice-recalculated DEO_Financial_Model_2026-11-30.xlsx,
converts DEO_Research_Document_2026-11-30.md & DEO_Valuation_Analysis_2026-11-30.md cleanly
with zero raw markdown tokens, embeds all 22 300-DPI PNG charts (<= 6.0" width), and appends
mandatory Data Sources (clickable hyperlinks) and Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

MODEL_PATH = Path("research/companies/DEO/models/DEO_Financial_Model_2026-11-30.xlsx")
RESEARCH_MD = Path("research/companies/DEO/reports/DEO_Research_Document_2026-11-30.md")
VALUATION_MD = Path("research/companies/DEO/reports/DEO_Valuation_Analysis_2026-11-30.md")
THESIS_MD = Path("research/companies/DEO/thesis.md")
CHARTS_DIR = Path("research/companies/DEO/reports/charts")
OUT_DOCX = Path("research/companies/DEO/reports/DEO_Initiation_Report_2026-11-30.docx")

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ALT_HEX = "F7F9FC"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x2F)


def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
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
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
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


def add_styled_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, `code`, and [text](url) markdown cleanly — zero raw tokens left."""
    # Strip markdown links [label](url) to clickable hyperlink or clean text
    clean = re.sub(r"`([^`]+)`", r"\1", text)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|\[[^\]]+\]\([^)]+\))")
    pos = 0
    for m in pattern.finditer(clean):
        if m.start() > pos:
            r = p.add_run(clean[pos:m.start()])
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
        elif tok.startswith("[") and "](" in tok:
            lm = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            if lm:
                add_hyperlink(p, lm.group(1), lm.group(2))
        pos = m.end()
    if pos < len(clean):
        r = p.add_run(clean[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, title: str, level: int = 1):
    title = re.sub(r"[*`]", "", title).strip()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 2)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pbdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pbdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.bold = True
    r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    r.font.color.rgb = NAVY_RGB
    return p


def add_body_para(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, bullet_char: str = "•", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    br = p.add_run(f"{bullet_char} ")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(size)
    br.font.color.rgb = NAVY_RGB
    add_styled_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.85):
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], title: str | None = None,
                     source: str | None = None, highlight_rows: set[int] | None = None,
                     right_align_from: int = 1, font_size: float = 8.2):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(re.sub(r"[*`]", "", title))
        rt.bold = True
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Repeat header row across pages
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for c_idx, h in enumerate(headers):
        cell = tbl.rows[0].cells[c_idx]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = re.sub(r"[*`]", "", str(h)).strip()
        if clean_h == "#":
            clean_h = "No."
        r = p.add_run(clean_h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    highlight_rows = highlight_rows or set()
    for r_idx, row_data in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        is_hi = r_idx in highlight_rows
        bg = TOTAL_HEX if is_hi else (ALT_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            cell = row_obj.cells[c_idx]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = re.sub(r"[*`]", "", str(val))
            r = p.add_run(clean_val)
            r.bold = is_hi or (c_idx == 0 and "**" in str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {re.sub(r'[*`]', '', source)}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(8.0)
        rs.font.color.rgb = GRAY_RGB


def render_markdown_section(doc, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None):
    """Convert structured Markdown text (headings, paragraphs, bullets, tables) into clean DOCX elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Markdown table block
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            hi_set = set()
            for r_i, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                while len(cells) < len(headers):
                    cells.append("")
                if any(w in cells[0].lower() for w in ("total", "blended", "median", "diageo plc", "prob.-weighted", "expected value")):
                    hi_set.add(r_i)
                body_rows.append(cells[:len(headers)])
            add_styled_table(doc, headers, body_rows, highlight_rows=hi_set, font_size=7.8)
            continue
        # Headings
        if line.startswith("## "):
            h_txt = line[3:].strip()
            add_section_heading(doc, h_txt, level=1)
            for key, (fname, cap, src) in chart_hooks.items():
                if key.lower() in h_txt.lower():
                    add_chart(doc, fname, cap, src)
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        # Numbered / bulleted list
        if re.match(r"^\s*[-*]\s+", line):
            add_bullet(doc, re.sub(r"^\s*[-*]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\s*\d+\.\s+", line):
            m_num = re.match(r"^\s*(\d+\.)\s+(.*)", line)
            if m_num:
                add_bullet(doc, m_num.group(2), bullet_char=m_num.group(1))
            i += 1
            continue
        # Source italic line
        if line.startswith("*Source:") and line.endswith("*"):
            ps = doc.add_paragraph()
            ps.paragraph_format.space_before = Pt(1)
            ps.paragraph_format.space_after = Pt(5)
            rs = ps.add_run(re.sub(r"[*`]", "", line).strip())
            rs.italic = True
            rs.font.name = "Calibri"
            rs.font.size = Pt(8.0)
            rs.font.color.rgb = GRAY_RGB
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, line)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "-"
    return f"{v:,.0f}" if v >= 0 else f"({abs(v):,.0f})"


def fmt_pct(v) -> str:
    if v is None:
        return "-"
    return f"{v * 100:.1f}%"


def fmt_px(v) -> str:
    if v is None:
        return "-"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None:
        return "-"
    return f"{v:.1f}x"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()
    # Page setup: 0.65" margins for dense institutional sell-side layout (usable width = 7.2", charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("DIAGEO PLC (NYSE: DEO / LSE: DGE.L)  |  INITIATING COVERAGE  |  NOVEMBER 30, 2026")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.8)
        rh.font.color.rgb = GRAY_RGB

        # Running Footer with Draft Warning + Dynamic Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.8)
        rf1.font.color.rgb = RED_RGB
        rf1.bold = True
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(7.8)
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Top Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.rows[0].cells[0]
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Institutional Title Banner
    t_tbl = doc.add_table(rows=1, cols=2)
    t_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = t_tbl.rows[0].cells[0], t_tbl.rows[0].cells[1]
    set_cell_shading(c0, NAVY_HEX)
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c0, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c1, top=80, bottom=80, left=60, right=100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n")
    r0a.bold = True
    r0a.font.name = "Calibri"
    r0a.font.size = Pt(10.0)
    r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Diageo plc (NYSE: DEO / LSE: DGE.L)")
    r0b.bold = True
    r0b.font.name = "Calibri"
    r0b.font.size = Pt(16.0)
    r0b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p0b = c0.add_paragraph()
    p0b.paragraph_format.space_after = Pt(0)
    r0c = p0b.add_run("Global Spirits & Beverage Alcohol  |  IFRS (USD)  |  4:1 NYSE ADR Ratio  |  FY Ends June 30")
    r0c.font.name = "Calibri"
    r0c.font.size = Pt(8.5)
    r0c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: BUY\n")
    r1a.bold = True
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(15.0)
    r1a.font.color.rgb = RGBColor(0xA9, 0xD1, 0x8E)
    r1b = p1.add_run(f"12M Price Target: ${ws_val['C9'].value:.2f}  (+{ws_val['C8'].value*100:.1f}%)\n")
    r1b.bold = True
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(11.0)
    r1b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r1c = p1.add_run(f"Price (2026-11-27): ${ws_val['C6'].value:.2f}  |  LSE: £19.37 -> £{ws_val['C12'].value:.2f}")
    r1c.font.name = "Calibri"
    r1c.font.size = Pt(8.5)
    r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Market Snapshot Strip
    snap_hdrs = ["Report Date", "Analyst Review", "Market Cap ($M)", "Operating EV ($M)", "52W Range (DEO)", "Fwd Yield (ADR)", "WACC / g / Exit"]
    snap_vals = [[
        "Nov 30, 2026",
        "[ANALYST NAME — REVIEW REQUIRED]",
        f"${ws_val['G5'].value:,.1f}",
        f"${ws_val['G11'].value:,.1f}",
        "$72.45 – $102.74",
        f"{ws_val['C10'].value*100:.1f}% ($2.00)",
        f"{ws_wacc['C26'].value*100:.2f}% / {ws_dcf['C19'].value*100:.2f}% / {ws_dcf['C20'].value:.1f}x",
    ]]
    add_styled_table(doc, snap_hdrs, snap_vals, right_align_from=2, font_size=7.8)

    # Headline Hook + 4 Quantified ■ Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(3)
    p_hook.paragraph_format.space_after = Pt(3)
    rh = p_hook.add_run("Sir Dave Lewis Clears the Deck: $1.0B Cost Reset, $3.2B+ Divestitures & Guinness Growth Drive 3.5:1 Asymmetric Upside")
    rh.bold = True
    rh.font.name = "Calibri"
    rh.font.size = Pt(11.0)
    rh.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiate Coverage at BUY with a $124.00 12-Month Target (+21.9% Price Upside / +23.9% Total Return):** Trading at just **11.4x FY26A Operating EV / Adjusted EBITDA** (11.2x FY27E) and **14.9x FY27E Pre-Exceptional P/E**, Diageo sits at a ~2.7x discount to Pure-Play Spirits peers (14.1x median) despite category-leading 32.7% EBITDA margins and #1 global spirits scale ($19.6B net sales). Our blended target (50% EOY DCF Perpetuity $130.65 / 25% DCF Exit $117.78 / 25% Comps $117.45) yields $124.13 unrounded ($124.00 rounded; LSE £23.65) and is cross-checked by a $114.88 Mark-to-Market SOTP deducting live USL NCI ($4.97B).",
        "**New Turnaround Leadership & $1.0B Self-Help Cost Program:** Appointed Jan 1, 2026, CEO **Sir Dave Lewis** (former Tesco turnaround CEO) — soon joined by incoming CFO **Joanne Wilson** (WPP/Britvic/Tesco) — launched a decisive reset: 52% dividend cut ($2.00/ADR, 30%–50% payout), $1.5B balance-sheet impairments, and **$1.0B of cumulative 3-year cost savings** ($850M operating framework + $150M supply chain) atop $540M Accelerate savings delivered in FY26, expanding Adjusted EBITDA margins +390 bps from 32.7% (FY26A) to 36.6% (FY31E) [ASSUMPTION].",
        "**$3.2B+ Contracted Divestitures Accelerate Deleveraging Inside 2.5x:** Pending H2 CY26 completion of the **$2.3B EABL sale to Asahi** (17x EBITDA, retaining capital-light Guinness royalties) plus USL's **₹16,660 Cr (~$1.78B gross) RCB cricket sale** cut Net Debt / Adjusted EBITDA from 3.34x (FY25A) and 3.11x (FY26A) to **2.43x in FY27E** and **1.93x in FY28E**, fortifying Moody's A3 / S&P A- ratings and unlocking $4.1B+ normalized Levered FCF by FY28E (~7.2% FCF yield).",
        "**Two-Speed Brand Portfolio Anchored by Guinness (+12% Org.) & Emerging Markets:** Secular momentum in **Guinness (+12% FY26 org.)**, **RTD (+15%)**, **Scotch (+2%)**, **LAC (+7.7%)**, and **India P&A (+7.1%)** lifted Q1 FY27 organic net sales back to positive territory (+1.4% total / +0.6% ex-EABL), bridging North America Spirits stabilization (-11.5% FY26A -> -3.6% Q1 FY27) on clean distributor inventories and lower agave costs. Key risks: prolonged US Tequila erosion (Don Julio/Casamigos), GLP-1/Gen-Z moderation, and $150M–$200M/yr US tariffs.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, bullet_char="■", size=8.6, space_after=2.2)

    # Figure 1 on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — Diageo plc (NYSE: DEO) 2-Year Share Price Performance vs. XLP & S&P 500",
              "Yahoo Finance closing prices through 2026-11-27; Diageo SEC Form 6-K filings.", width_in=5.45)

    # Page 1 Summary Financial Table (FY2024A-FY2029E)
    p1_cols = [3, 4, 5, 6, 7, 8]  # FY24A..FY29E
    p1_hdrs = ["Key Financials ($M / 4:1 ADR)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["Net Sales YoY Growth %"] + [fmt_pct(ws_is.cell(8, c).value) for c in p1_cols],
        ["Gross Margin (% Net Sales)"] + [fmt_pct(ws_is.cell(11, c).value) for c in p1_cols],
        ["Pre-Exc Operating Profit ($M)"] + [fmt_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(42, c).value) for c in p1_cols],
        ["Adjusted EBITDA Margin %"] + [fmt_pct(ws_is.cell(43, c).value) for c in p1_cols],
        ["IFRS Diluted EPS ($/ADR)"] + [fmt_px(ws_is.cell(37, c).value) for c in p1_cols],
        ["Pre-Exc Diluted EPS ($/ADR)"] + [fmt_px(ws_is.cell(39, c).value) for c in p1_cols],
        ["Dividend per 4:1 ADR ($)"] + [fmt_px(ws_is.cell(46, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(34, c).value) for c in p1_cols],
        ["Net Debt / Adj. EBITDA (x)"] + [fmt_x(ws_bs.cell(53, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows,
                     title="Summary Financial Model & Valuation Metrics (FY2024A–FY2029E Base Case [ASSUMPTION])",
                     source="Diageo Form 20-F (FY24A–FY26A); Model Income Statement, Cash Flow & Balance Sheet tabs (FY27E–FY29E Base Case).",
                     highlight_rows={0, 4, 7, 9, 10}, font_size=7.8)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    toc_outline = [
        ("Executive Tear Sheet & Financial Summary", "Page 1"),
        ("Section 1: Investment Thesis, Pillars & Catalyst Calendar", "Core Thesis, Scorecard & Asymmetric Risk/Reward"),
        ("Section 2: Company 101 — Business, History, Management, Products & GTM", "Full Task 1 Research & Category/Regional Deep-Dive"),
        ("Section 3: Industry Landscape, Competitive Moat, TAM & Risk Assessment", "GLP-1/Gen-Z Debate, Tariffs, 9-Peer Benchmarking & 12 Risks"),
        ("Section 4: Financial Analysis, 5-Year Projections & Scenario Analysis", "Integrated 3-Statement IFRS Model (FY2023A–FY2031E) & Case 1/2/3"),
        ("Section 5: Valuation Analysis — WACC, EOY DCF, Comps & Mark-to-Market SOTP", "5x5 Sensitivity Matrix, Peer Spread, Football Field & Target Price"),
        ("Appendix A: Data Sources & Primary Filing References", "Clickable SEC EDGAR & Market Data Hyperlinks"),
        ("Appendix B: Disclosures & Important Disclaimers", "Draft Notice, Methodology Guardrails & Analyst Sign-Off"),
    ]
    add_styled_table(doc, ["Report Section", "Scope & Key Analytical Deliverables"], [[a, b] for a, b in toc_outline],
                     title="Initiating Coverage Report Roadmap", right_align_from=2, font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & CATALYST CALENDAR
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Section 1: Investment Thesis, Pillars & Catalyst Calendar", level=1)
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    # Strip header block above ## 1. Core Investment Thesis
    idx_t = thesis_txt.find("## 1.")
    if idx_t >= 0:
        thesis_body = thesis_txt[idx_t:].split("---\n*DRAFT")[0]
        render_markdown_section(doc, thesis_body)
    add_chart(doc, "chart_33_bear_base_bull_targets.png",
              "Figure 33 — Bear / Base / Bull Implied ADR Prices & Probability-Weighted Expected Value",
              "Model Valuation Summary & Scenarios tabs (Case 1 Bear $93.61 / Case 2 Base $124.13 / Case 3 Bull $156.36).", width_in=5.6)

    # =========================================================================
    # SECTIONS 2 & 3: COMPANY 101 & INDUSTRY / COMPETITION / RISKS (VERBATIM TASK 1)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Section 2: Company 101 — Business Overview, History, Leadership & Portfolio", level=1)
    res_txt = RESEARCH_MD.read_text(encoding="utf-8")
    idx_1 = res_txt.find("## 1. Company Overview")
    idx_6 = res_txt.find("## 6. Industry Overview")
    idx_10 = res_txt.find("## 10. Data Sources")

    part_company = res_txt[idx_1:idx_6]
    render_markdown_section(doc, part_company, chart_hooks={
        "1. company overview": ("chart_06_regional_ebit_margin_comparison.png",
                                "Figure 6 — FY2026A Regional Profit Pool & Pre-Exceptional Operating Margin",
                                "Diageo plc FY2026 Form 20-F Note 2(a), p. 151 (filed 2026-08-18)."),
        "4. products": ("chart_05_category_organic_growth_fy26.png",
                        "Figure 5 — Two-Speed Portfolio: FY2026A Organic Net Sales Growth by Brand & Category",
                        "Diageo plc FY2026 Form 20-F Category and Brand Review, p. F-9 (filed 2026-08-18)."),
    })
    add_chart(doc, "chart_15_moet_hennessy_contribution.png",
              "Figure 15 — 34% Moët Hennessy & Associates: Equity Earnings, Dividends & Book Carrying Value",
              "Diageo FY2025 & FY2026 Form 20-F Note 6 (Moët Hennessy carrying value $5,107M of $5,284M total).", width_in=5.6)

    doc.add_page_break()
    add_section_heading(doc, "Section 3: Industry Overview, Competitive Landscape, TAM & Risk Assessment", level=1)
    part_ind = res_txt[idx_6:idx_10]
    render_markdown_section(doc, part_ind)

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, 5-YEAR PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Section 4: Financial Analysis, 5-Year Projections & Scenario Analysis", level=1)

    add_body_para(doc,
        "Our integrated 3-statement IFRS financial model (DEO_Financial_Model_2026-11-30.xlsx, 1,452 live Excel formulas, "
        "0 errors, Balance Sheet Check = $0.00 across Bear, Base, and Bull) captures four full audited fiscal years "
        "(FY2023A–FY2026A, anchored to Diageo's FY2025 and FY2026 Form 20-F filings) and five explicit forecast years "
        "(FY2027E–FY2031E). Every projection driver is tagged [ASSUMPTION] and linked live to the single workbook Case selector "
        "(Scenarios!B4). Stock-Based Compensation ($44M FY26A; 0.25% of Net Sales projected) is strictly expensed inside IFRS "
        "Operating Profit and Unlevered Free Cash Flow."
    )

    add_section_heading(doc, "4.1 Revenue Model: Geographic Segments, EABL Exit & Product Mix", level=2)
    add_body_para(doc,
        "Reported Net Sales contracted -3.0% in FY2026A to $19,643M (-2.0% organic) as severe US Spirits (-11.5% org.) and "
        "Chinese White Spirits (-47% org.) headwinds overshadowed robust gains in Europe (+5.7% reported), LAC (+16.9% reported / "
        "+7.7% org.), and Guinness (+12% org.). Q1 FY2027 (ended September 30, 2026) marked an early inflection point: reported "
        "net sales rose +1.2% to $4,931M (+1.4% organic / +0.6% ex-EABL), led by LAC (+4.8%), APAC (+4.1%), India (+3.4%), and "
        "EMEA (+2.4%) offsetting softer North America (-3.6%). For FY2027E Base Case, we project reported Net Sales of $19,153M "
        "(-2.5% reported), modeling North America down -4.5% (in line with CMD 'down MSD' guidance) and Africa down -35.0% in "
        "both FY27E and FY28E to capture mid-FY27E deconsolidation of East African Breweries (~$1.0B annual sales) upon closure "
        "of the $2.3B Asahi sale, partially offset by capital-light Guinness/spirits licensing royalties flowing into Corporate. "
        "From FY2029E through FY2031E on a clean post-EABL base, consolidated Net Sales compound at +3.9% to +4.1% annually to "
        "$21,827M (+2.13% 5-year reported CAGR; ~+3.3% underlying ex-EABL) [ASSUMPTION]."
    )

    all_cols = list(range(2, 11))  # FY23A..FY31E
    yr_hdrs = [ws_is.cell(4, c).value for c in all_cols]
    reg_rows = []
    for r in range(6, 13):
        reg_rows.append([ws_rev.cell(r, 1).value] + [fmt_m(ws_rev.cell(r, c).value) for c in all_cols])
    reg_rows.append(["Net Sales YoY Growth %"] + [fmt_pct(ws_rev.cell(13, c).value) if c > 2 else "-" for c in all_cols])
    reg_rows.append(["Add: Excise Duties"] + [fmt_m(ws_rev.cell(16, c).value) for c in all_cols])
    reg_rows.append(["Total IFRS Gross Sales (Statutory)"] + [fmt_m(ws_rev.cell(17, c).value) for c in all_cols])
    add_styled_table(doc, ["Geographic Segment ($M)"] + yr_hdrs, reg_rows,
                     title="Table 1 — Revenue Model by GAAP Geographic Region & IFRS Gross Sales Reconciliation (FY2023A–FY2031E)",
                     source="Diageo Form 20-F Note 2(a) (FY23A–FY26A); Model Revenue Model tab (FY27E–FY31E Base Case [ASSUMPTION]).",
                     highlight_rows={6, 9}, font_size=7.4)

    add_chart(doc, "chart_02_net_sales_and_growth.png",
              "Figure 2 — Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2023A–FY2031E)",
              "Diageo Form 20-F & Model Income Statement (Base Case [ASSUMPTION]).", width_in=5.7)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Net Sales by Product Category — Stacked Area (FY2023A–FY2031E)",
              "Diageo FY2026 Form 20-F p. 3 & F-9; Model Revenue Model tab (FY27E–FY31E [ASSUMPTION]).", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Net Sales by GAAP Geographic Region — Stacked Bar (FY2023A–FY2031E)",
              "Diageo Form 20-F Note 2(a); Model Revenue Model tab (reflects H2 FY27E EABL exit [ASSUMPTION]).", width_in=5.8)
    add_chart(doc, "chart_07_q1_fy27_regional_inflection.png",
              "Figure 7 — Q1 FY2027 (Ended Sep 30, 2026) Organic Volume, Price/Mix & Net Sales by Region",
              "Diageo plc Fiscal 27 Q1 Trading Statement (Form 6-K, filed 2026-11-05).", width_in=5.7)

    add_section_heading(doc, "4.2 Income Statement, Margin Reset & $1.0B Operating Leverage", level=2)
    add_body_para(doc,
        "Profitability inflection is the centerpiece of Sir Dave Lewis's turnaround. Following $540M of Accelerate savings already "
        "secured in FY2026 (which drove +116 bps organic operating margin expansion to 28.9% pre-exceptionals despite -2.0% organic "
        "sales), Diageo's August 2026 CMD unveiled $1.0B in incremental 3-year savings: ~$850M from redesigning the global operating "
        "framework (~40% captured in FY27E, balance in FY28E) and ~$150M from supply chain agility (~25% in FY27E). Our Base Case "
        "models Gross Margin expanding +210 bps from 59.5% (FY26A) to 61.6% (FY31E) via supply-chain efficiencies, falling agave "
        "costs, and Guinness/Scotch mix offsetting ~$150M–$200M US tariff drag. Meanwhile, Marketing stabilizes at a healthy 16.3%–16.8% "
        "of Net Sales (protecting brand equity), while Pre-Exceptional Other Operating Items drop -260 bps from 14.5% (FY26A) to "
        "11.9% (FY31E). After absorbing $450M of final CMD restructuring charges in FY27E ($350M op framework + $100M supply chain), "
        "IFRS Operating Profit recovers sharply from $3,156M (16.1%) in FY26A to $5,353M (27.9%) in FY27E and $7,181M (32.9%) by "
        "FY31E, lifting Pre-Exceptional Diluted EPS per 4:1 ADR from $6.59 (FY26A) to $6.82 (FY27E) and $9.64 (FY31E; +7.9% CAGR) [ASSUMPTION]."
    )

    is_extract = [
        (5, "Total Revenue (IFRS Sales)", fmt_m),
        (6, "Less: Excise Duties", fmt_m),
        (7, "Net Sales", fmt_m),
        (9, "Cost of Sales", fmt_m),
        (10, "Gross Profit", fmt_m),
        (11, "Gross Margin (% Net Sales)", fmt_pct),
        (12, "Marketing Investment", fmt_m),
        (14, "Other OpEx (ex-Exc., incl. SBC)", fmt_m),
        (15, "Pre-Exc Operating Profit (EBIT)", fmt_m),
        (17, "Exceptional Operating Items", fmt_m),
        (18, "Operating Profit (IFRS EBIT)", fmt_m),
        (21, "Finance Income", fmt_m),
        (22, "Finance Charges", fmt_m),
        (23, "Associates & JVs (34% MH)", fmt_m),
        (24, "Profit Before Taxation", fmt_m),
        (25, "Income Tax Expense", fmt_m),
        (27, "Net Income (IFRS Profit)", fmt_m),
        (29, "Parent Shareholders' Profit", fmt_m),
        (42, "Adjusted EBITDA (Pre-Exc.)", fmt_m),
        (43, "Adjusted EBITDA Margin %", fmt_pct),
        (37, "IFRS Diluted EPS ($/4:1 ADR)", fmt_px),
        (39, "Pre-Exc Diluted EPS ($/4:1 ADR)", fmt_px),
        (46, "Annual Dividend ($/4:1 ADR)", fmt_px),
    ]
    is_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in all_cols] for r, lbl, fn in is_extract]
    add_styled_table(doc, ["Income Statement ($M / ADR)"] + yr_hdrs, is_rows,
                     title="Table 2 — Consolidated Income Statement (IFRS, FY2023A–FY2031E Base Case)",
                     source="Diageo FY2025 & FY2026 Form 20-F (FY23A–FY26A); Model Income Statement tab (FY27E–FY31E [ASSUMPTION]).",
                     highlight_rows={2, 4, 8, 10, 16, 18, 21}, font_size=7.2)

    add_chart(doc, "chart_08_gross_vs_ebitda_margins.png",
              "Figure 8 — Profitability Margin Recovery & $1.0B Cost Reset Leverage (FY2023A–FY2031E)",
              "Diageo Form 20-F & Model Income Statement (Base Case [ASSUMPTION]).", width_in=5.7)
    add_chart(doc, "chart_09_marketing_and_opex_leverage.png",
              "Figure 9 — Operating Framework Cost Discipline: Marketing & Overhead % of Net Sales",
              "Diageo Form 20-F & Model Income Statement ($850M Op Framework savings [ASSUMPTION]).", width_in=5.7)
    add_chart(doc, "chart_10_eps_and_dps_trajectory.png",
              "Figure 10 — 4:1 ADR Diluted EPS (IFRS vs. Pre-Exceptional) & Dividend Reset Trajectory",
              "Diageo Form 20-F Note 18(d) & Model Income Statement (4:1 ADR basis [ASSUMPTION]).", width_in=5.7)

    add_section_heading(doc, "4.3 Cash Flow Inflection, Balance Sheet Deleveraging & Credit Quality", level=2)
    add_body_para(doc,
        "Free cash flow generation is inflecting dramatically under tighter capital discipline. FY2026A CapEx stepped down $415M "
        "YoY to $1,197M (6.1% of Net Sales), lifting Levered FCF (CFO minus CapEx) by +$510M to $3,195M ($3,211M Diageo definition). "
        "In FY2027E, CapEx tracks CMD guidance at ~$1,264M (6.6%) alongside a $400M restructuring provision cash unwind, yielding "
        "$3,032M Levered FCF ($2.0B+ even under management's conservative $850M cash exceptional sensitivity). From FY2028E onward, "
        "as restructuring ends and CapEx normalizes toward 5.2%–5.8% of Net Sales alongside gradual maturing-inventory DIO optimization "
        "(483 days -> 452 days), Levered FCF surges to $4,110M in FY2028E and $4,967M by FY2031E. Combined with $2,300M of contracted "
        "EABL sale proceeds in FY2027E and ~$1.1B/yr cash preserved via the 52% dividend reset, Gross Borrowings drop from $21,511M "
        "(FY26A) to $17,503M (FY27E) and $12,924M (FY29E), pushing Net Debt / Adjusted EBITDA from 3.11x (FY26A) to 2.43x (FY27E) "
        "and 1.93x (FY28E) — enabling share buyback resumption ($750M–$1,000M/yr) beginning FY2029E while safeguarding Moody's A3 / "
        "S&P A- ratings [ASSUMPTION]."
    )

    cf_extract = [
        (6, "Consolidated Net Income", fmt_m),
        (7, "D&A & Impairments", fmt_m),
        (8, "Stock-Based Compensation", fmt_m),
        (10, "Working Capital Changes", fmt_m),
        (11, "Dividends Rec. from Associates", fmt_m),
        (13, "Cash from Operations (CFO)", fmt_m),
        (17, "Capital Expenditures", fmt_m),
        (18, "Sale of Businesses (EABL FY27E)", fmt_m),
        (20, "Cash from Investing (CFI)", fmt_m),
        (22, "Net Debt Issuance / (Repayment)", fmt_m),
        (23, "Equity Dividends Paid", fmt_m),
        (24, "Share Buybacks", fmt_m),
        (26, "Cash from Financing (CFF)", fmt_m),
        (30, "Ending Cash & Equivalents", fmt_m),
        (34, "Levered Free Cash Flow (CFO-CapEx)", fmt_m),
    ]
    cf_rows = [[lbl] + [fn(ws_cf.cell(r, c).value) for c in all_cols] for r, lbl, fn in cf_extract]
    add_styled_table(doc, ["Cash Flow Statement ($M)"] + yr_hdrs, cf_rows,
                     title="Table 3 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2023A–FY2031E)",
                     source="Diageo Form 20-F (FY23A–FY26A); Model Cash Flow Statement tab (FY27E–FY31E Base Case [ASSUMPTION]).",
                     highlight_rows={5, 8, 12, 13, 14}, font_size=7.2)

    bs_extract = [
        (6, "Intangibles & Goodwill", fmt_m),
        (7, "PP&E (Net)", fmt_m),
        (8, "Associates & JVs (34% MH)", fmt_m),
        (14, "Inventories (Maturing Spirits)", fmt_m),
        (16, "Cash & Cash Equivalents", fmt_m),
        (20, "TOTAL ASSETS", fmt_m),
        (33, "Total Borrowings (Gross Debt)", fmt_m),
        (35, "TOTAL LIABILITIES", fmt_m),
        (41, "Parent Shareholders' Equity", fmt_m),
        (42, "Non-Controlling Interests", fmt_m),
        (43, "TOTAL EQUITY", fmt_m),
        (45, "Balance Check (A - L - E = 0)", fmt_m),
        (51, "Net Debt (Borrowings - Cash)", fmt_m),
        (53, "Net Debt / Adjusted EBITDA (x)", fmt_x),
    ]
    bs_rows = [[lbl] + [fn(ws_bs.cell(r, c).value) for c in all_cols] for r, lbl, fn in bs_extract]
    add_styled_table(doc, ["Balance Sheet & Credit ($M)"] + yr_hdrs, bs_rows,
                     title="Table 4 — Consolidated Balance Sheet Highlights & Deleveraging Metrics (FY2023A–FY2031E)",
                     source="Diageo Form 20-F (FY23A–FY26A); Model Balance Sheet tab (Balance Check = 0.00 across all years [ASSUMPTION]).",
                     highlight_rows={5, 6, 7, 10, 11, 13}, font_size=7.2)

    add_chart(doc, "chart_11_fcf_and_capex_discipline.png",
              "Figure 11 — Cash Flow Inflection: CFO, CapEx Step-Down & Levered FCF (FY2023A–FY2031E)",
              "Diageo Form 20-F & Model Cash Flow Statement (Base Case [ASSUMPTION]).", width_in=5.7)
    add_chart(doc, "chart_12_deleveraging_trajectory.png",
              "Figure 12 — Deleveraging Trajectory: Gross Debt, Net Debt & Leverage vs. 2.5x–3.0x Target",
              "Diageo Form 20-F Note 17 & Model Balance Sheet (reflects FY27E EABL sale [ASSUMPTION]).", width_in=5.7)
    add_chart(doc, "chart_13_debt_maturity_wall.png",
              "Figure 13 — FY2026A Debt Maturity Schedule ($21.5B Gross Borrowings)",
              "Diageo plc FY2026 Form 20-F Note 17, p. 187 (Moody's A3 / S&P A- Stable).", width_in=5.4)
    add_chart(doc, "chart_14_working_capital_cycle.png",
              "Figure 14 — Working Capital Efficiency: Maturing Spirits DIO, DSO, DPO & CCC",
              "Diageo Form 20-F & Model Balance Sheet tab (FY27E–FY31E [ASSUMPTION]).", width_in=5.6)

    add_section_heading(doc, "4.4 Bear / Base / Bull Scenario Analysis (Live Case 1 / 2 / 3)", level=2)
    add_body_para(doc,
        "Our workbook implements a single Case selector (Scenarios!B4) toggling all revenue, margin, CapEx, associate, and terminal "
        "assumptions simultaneously across all 9 tabs with $0.00 balance checks in every scenario. In the Bear Case (20% probability, "
        "$93.61 blended / $94 rounded), prolonged North America contraction (-7.5% FY27E, -2.0% FY28E), GLP-1 drag, and tariff "
        "absorption cap FY26–31E Net Sales CAGR at -0.25% and FY31E Adjusted EBITDA margin at 34.4%, yet debt paydown still pulls "
        "FY27E leverage to 2.70x, limiting equity downside to -7.6%. In the Bull Case (20% probability, $156.36 blended / $156 "
        "rounded, +53.4% upside), faster US Tequila recovery, full $1.0B+ cost leverage (38.7% FY31E Adjusted EBITDA margin), and "
        "multiple expansion to 13.0x exit EV/EBITDA drive a +3.78% Net Sales CAGR and $5.8B FY31E FCF [ASSUMPTION]."
    )
    add_chart(doc, "chart_16_scenario_net_sales_ebitda.png",
              "Figure 16 — Bear / Base / Bull Operating Scenarios: Net Sales & Adjusted EBITDA ($B)",
              "Model Scenarios tab (Live Case 1/2/3 LibreOffice recalculations [ASSUMPTION]).", width_in=5.9)

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (WACC, EOY DCF, COMPS, SOTP & FOOTBALL FIELD)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Section 5: Valuation Analysis & 12-Month Price Target", level=1)
    val_txt = VALUATION_MD.read_text(encoding="utf-8")
    idx_v1 = val_txt.find("## 1. Executive Valuation Summary")
    val_body = val_txt[idx_v1:].split("---\n*DRAFT")[0]
    render_markdown_section(doc, val_body, chart_hooks={
        "4. discounted cash flow": ("chart_29_dcf_value_bridge_waterfall.png",
                                    "Figure 29 — Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($B)",
                                    "Model DCF tab (EOY discounting, WACC 7.19%, g 2.25%; 557.75M diluted 4:1 ADRs)."),
        "5. comparable company": ("chart_30_comps_margin_vs_multiple.png",
                                  "Figure 30 — Relative Valuation: EBITDA Margin vs. LTM EV/EBITDA Across 9 Beverage Peers",
                                  "Model Comparable Companies tab (Market Close 2026-11-27; DEO Operating EV ex-Associates)."),
        "6. valuation reconciliation": ("chart_32_valuation_football_field.png",
                                        "Figure 32 — Diageo plc (NYSE: DEO) Valuation Football Field ($/4:1 ADR)",
                                        "Model Valuation Summary tab (50% DCF Perp / 25% DCF Exit / 25% Comps; SOTP Cross-Check)."),
    })

    # Embed 5x5 Sensitivity Heatmap & Full Peer Comps Table + Chart 31 explicitly!
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 28 — DCF 5x5 Sensitivity Heatmap: Implied ADR Share Price ($) — WACC vs. Terminal g",
              "Model DCF tab live SUMPRODUCT sensitivity grid (Base WACC 7.19%, g 2.25% -> $130.65).", width_in=5.5)

    # Full 9-Peer + DEO + KO/PEP Comps Table directly from Excel
    comp_hdrs = ["Company", "Ticker", "Sub-Sector", "Mkt Cap ($M)", "EV ($M)", "LTM Rev ($M)", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    hi_comp = set()
    for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22, 24, 27, 28]:
        idx_out = len(comp_rows)
        if r in (18, 22, 24):
            hi_comp.add(idx_out)
        comp_rows.append([
            str(ws_comps.cell(r, 1).value or ""),
            str(ws_comps.cell(r, 2).value or ""),
            str(ws_comps.cell(r, 3).value or ""),
            fmt_m(ws_comps.cell(r, 5).value) if ws_comps.cell(r, 5).value else "-",
            fmt_m(ws_comps.cell(r, 9).value) if ws_comps.cell(r, 9).value else "-",
            fmt_m(ws_comps.cell(r, 10).value) if ws_comps.cell(r, 10).value else "-",
            fmt_pct(ws_comps.cell(r, 12).value) if ws_comps.cell(r, 12).value is not None else "-",
            fmt_x(ws_comps.cell(r, 13).value) if ws_comps.cell(r, 13).value is not None else "-",
            fmt_x(ws_comps.cell(r, 14).value) if ws_comps.cell(r, 14).value is not None else "-",
            fmt_x(ws_comps.cell(r, 15).value) if ws_comps.cell(r, 15).value is not None else "-",
        ])
    add_styled_table(doc, comp_hdrs, comp_rows,
                     title="Table 5 — Complete Global Spirits & Beverage Alcohol Comparable Companies Spread (Market Close: 2026-11-27)",
                     source="Model Comparable Companies tab; SEC filings, Annual Reports & Yahoo Finance (2026-11-27). KO & PEP shown as CPG reference only.",
                     highlight_rows=hi_comp, right_align_from=3, font_size=7.3)

    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 31 — Peer Trading Multiples Comparison: LTM EV/EBITDA & Forward P/E",
              "Model Comparable Companies tab (Market Close 2026-11-27).", width_in=5.9)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Data Sources & Primary Filing References", level=1)
    refs = [
        ("Diageo plc FY2026 Form 20-F (Year ended June 30, 2026; filed 2026-08-18, CIK 0000835403)", "https://www.sec.gov/Archives/edgar/data/835403/000162828026057529/deo-20260630.htm"),
        ("Diageo plc FY2025 Form 20-F (Year ended June 30, 2025; filed 2025-08-14)", "https://www.sec.gov/Archives/edgar/data/835403/000083540325000021/deo-20250630.htm"),
        ("Diageo plc Fiscal 27 Q1 Trading Statement (Form 6-K, filed 2026-11-05)", "https://www.sec.gov/Archives/edgar/data/835403/000165495426009530/a8687b.htm"),
        ("Diageo plc Capital Markets Day & Medium-Term Outlook (Form 6-K, filed 2026-08-06)", "https://www.sec.gov/Archives/edgar/data/835403/000165495426007324/a6093p.htm"),
        ("Diageo plc Preliminary Results 2026 (Form 6-K, filed 2026-08-06)", "https://www.sec.gov/Archives/edgar/data/835403/000165495426007321/a6068p.htm"),
        ("Diageo plc Restated Regional Financial Results (Form 6-K, filed 2026-10-13)", "https://www.sec.gov/Archives/edgar/data/835403/000165495426008912/a6365y.htm"),
        ("Diageo plc Directorate Change — Joanne Wilson CFO Appointment (Form 6-K, filed 2026-09-23)", "https://www.sec.gov/Archives/edgar/data/835403/000165495426008525/a8730v.htm"),
        ("Diageo plc Agreement to Sell 65% EABL Stake to Asahi (Form 6-K, filed 2025-12-17)", "https://www.sec.gov/Archives/edgar/data/835403/000165495425014035/a8411l.htm"),
        ("Diageo plc Appointment of Sir Dave Lewis as CEO (Form 6-K, filed 2025-11-10)", "https://www.sec.gov/Archives/edgar/data/835403/000165495425012732/a8438g.htm"),
        ("Diageo Debt Investors & Credit Ratings (Moody's A3 / S&P A-, Stable)", "https://www.diageo.com/en/investors/debt-investors"),
        ("Remy Cointreau H1 2026-27 Results & Strategic Update (released 2026-11-25)", "https://news.remy-cointreau.com/half-year-results-2026-27-and-strategic-update/"),
    ]
    for idx_r, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2.5)
        r_n = p.add_run(f"{idx_r}. {label}: ")
        r_n.font.name = "Calibri"
        r_n.font.size = Pt(8.8)
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX B: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status & Internal Review Notice:** This document is staged strictly as a DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared as an internal analytical work product and must not be published, redistributed externally, or relied upon by any person as personalized investment advice, a solicitation, or an offer to buy or sell securities.",
        "**Rating Scale & Valuation Methodology Disclosure:** Ratings follow the standardized institutional 12-month expected return scale: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%). All per-share valuation targets, EPS, and dividends are stated on Diageo's 4:1 NYSE ADR basis (1 DEO ADR = 4 LSE: DGE.L ordinary shares) with GBP LSE equivalents converted at the November 27, 2026 spot GBP/USD rate of 1.3107.",
        "**Forward Estimates & Non-GAAP Reconciliation:** All forward-looking financial projections (FY2027E–FY2031E), WACC parameters, terminal growth rates, exit multiples, and scenario probabilities represent explicit analyst estimates [ASSUMPTION] subject to material uncertainty. Statutory IFRS metrics (including Gross Sales, Reported Operating Profit, and Consolidated Net Income) are separated explicitly from Non-GAAP measures (Net Sales, Pre-Exceptional Operating Profit, Adjusted EBITDA, and Pre-Exceptional EPS). Stock-Based Compensation is strictly expensed in IFRS EBIT and DCF UFCF. Terminal Value represents 80.4% of Base DCF Operating EV, exceeding the 50%–70% mature-company diagnostic benchmark due to low defensive WACC (7.19%) and FY27E restructuring cash drag; assumptions were not arbitrarily tuned and are cross-checked via Exit Multiple DCF ($117.78), Trading Comps ($117.45), and Mark-to-Market SOTP ($114.88).",
        "**Analyst Certification & Supervisory Sign-Off:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Report Date: November 30, 2026  |  Market Data Cut-Off: November 27, 2026.",
    ]
    for d in disclosures:
        add_body_para(doc, d, space_after=4.0, size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report at {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
