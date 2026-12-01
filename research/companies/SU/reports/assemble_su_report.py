#!/usr/bin/env python3
"""
Task 5: Institutional DOCX Initiation Report Assembler for Suncor Energy Inc. (NYSE: SU / TSX: SU.TO)
Assembles research/companies/SU/reports/SU_Initiation_Report_2026-11-30.docx from:
  - Task 1: SU_Research_Document_2026-11-30.md (verbatim Company 101 prose, zero raw markdown tokens)
  - Task 2 & 3: SU_Financial_Model_2026-11-30.xlsx (data_only=True cached values) & SU_Valuation_Analysis_2026-11-30.md
  - Task 4: 22 institutional 300-DPI PNG charts (<= 5.8" width)
  - Mandatory Appendices: Data Sources (clickable hyperlinks) & Disclosures / Important Disclaimers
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
from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parents[4]
SU_DIR = REPO_ROOT / "research" / "companies" / "SU"
MODEL_PATH = SU_DIR / "models" / "SU_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = SU_DIR / "reports" / "SU_Research_Document_2026-11-30.md"
VALUATION_MD = SU_DIR / "reports" / "SU_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = SU_DIR / "reports" / "charts"
OUT_DOCX = SU_DIR / "reports" / "SU_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_GREY_HEX = "F2F2F2"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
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


def set_table_borders(table, color="CCCCCC") -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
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
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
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


def add_inline_formatted_text(paragraph, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse **bold**, *italic*, `code`, and [label](url) cleanly into native Word runs (ZERO raw markdown!)."""
    # Strip any stray markdown links to clean text or hyperlink
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`|\[[^\]]+\]\(https?://[^)]+\))")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = paragraph.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        elif tok.startswith("`") and tok.endswith("`"):
            r = paragraph.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB
        elif tok.startswith("["):
            lm = re.match(r"\[([^\]]+)\]\((https?://[^)]+)\)", tok)
            if lm:
                add_hyperlink(paragraph, lm.group(1), lm.group(2))
        pos = m.end()
    if pos < len(text):
        r = paragraph.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        run.bold = True
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)


def add_body_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_text(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, glyph: str = "■ ", font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run(glyph)
    r.font.name = "Calibri"
    r.font.size = Pt(font_size)
    r.font.color.rgb = NAVY_RGB
    r.bold = True
    add_inline_formatted_text(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.8) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(caption)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.9)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(1)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    subhdr_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    subhdr_rows = subhdr_rows or set()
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

    # Header row (repeat on page breaks)
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for idx, htxt in enumerate(headers):
        cell = hdr_row.cells[idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(htxt)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for r_i, r_vals in enumerate(rows):
        row_obj = tbl.rows[r_i + 1]
        row_obj._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hi = r_i in highlight_rows
        is_sub = r_i in subhdr_rows
        bg = TOTAL_HEX if is_hi else (SUBHDR_HEX if is_sub else (LIGHT_GREY_HEX if r_i % 2 == 1 else "FFFFFF"))
        for c_i, val in enumerate(r_vals):
            cell = row_obj.cells[c_i]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_hi or is_sub
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for idx, w in enumerate(col_widths):
                row_obj.cells[idx].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file into sections keyed by '## N. Title'."""
    sections: dict[str, list[str]] = {}
    cur = None
    for line in md_path.read_text(encoding="utf-8").splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        elif cur is not None:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert markdown paragraphs, subheadings, bullets, and tables cleanly into native Word elements."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip().replace("**", "").replace("*", "") for c in tl.strip("|").split("|")]
                    if len(cells) == len(headers):
                        body_rows.append(cells)
                if body_rows:
                    add_styled_table(doc, headers, body_rows, font_size=7.4)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, txt, glyph="■ " if line.startswith("- ") else "• ")
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, line)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_ps(v, prefix="C$") -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({prefix}{abs(v):,.2f})" if v < 0 else f"{prefix}{v:,.2f}"


def fmt_pct(v) -> str:
    return "—" if v is None else f"{float(v) * 100:.1f}%"


def fmt_x(v) -> str:
    return "—" if v is None else f"{float(v):.1f}x"


def build_report() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_secs = parse_md_sections(RESEARCH_MD)

    doc = Document()

    # Configure margins (0.75" L/R, 0.65" T/B -> 7.0" usable width; charts capped <= 5.8"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)

        # Running Header (pages 2+)
        section.different_first_page_header_footer = True
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Suncor Energy Inc. (NYSE: SU / TSX: SU.TO)  |  Initiating Coverage")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = GREY_RGB

        # Running Footer (pages 2+ and page 1)
        for ftr_obj in (section.first_page_footer, section.footer):
            fp = ftr_obj.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Page ")
            r1.font.name = "Calibri"
            r1.font.size = Pt(8.0)
            r1.font.color.rgb = GREY_RGB
            r_pg = fp.add_run()
            r_pg.font.name = "Calibri"
            r_pg.font.size = Pt(8.0)
            add_field(r_pg, "PAGE")
            r2 = fp.add_run(" of ")
            r2.font.name = "Calibri"
            r2.font.size = Pt(8.0)
            r2.font.color.rgb = GREY_RGB
            r_num = fp.add_run()
            r_num.font.name = "Calibri"
            r_num.font.size = Pt(8.0)
            add_field(r_num, "NUMPAGES")

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # ==========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_cell = b_tbl.rows[0].cells[0]
    shade_cell(b_cell, RED_HEX)
    set_cell_margins(b_cell, top=40, bottom=40, left=80, right=80)
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(9.5)
    br.font.color.rgb = WHITE_RGB

    # Title Banner + Rating Box (2-column header layout)
    h_tbl = doc.add_table(rows=1, cols=2)
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = h_tbl.rows[0].cells
    c_left.width = Inches(4.5)
    c_right.width = Inches(2.5)
    shade_cell(c_left, NAVY_HEX)
    shade_cell(c_right, SUBHDR_HEX)
    set_cell_margins(c_left, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_right, top=80, bottom=80, left=80, right=80)

    lp1 = c_left.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(2)
    r = lp1.add_run("INITIATING COVERAGE  |  NORTH AMERICAN INTEGRATED ENERGY")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    lp2 = c_left.add_paragraph()
    lp2.paragraph_format.space_after = Pt(2)
    r = lp2.add_run("Suncor Energy Inc.")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(18)
    r.font.color.rgb = WHITE_RGB

    lp3 = c_left.add_paragraph()
    lp3.paragraph_format.space_after = Pt(2)
    r = lp3.add_run("NYSE: SU  |  TSX: SU.TO  |  SEC Form 40-F CIK: 0000311337")
    r.font.name = "Calibri"
    r.font.size = Pt(9.0)
    r.font.color.rgb = WHITE_RGB

    lp4 = c_left.add_paragraph()
    lp4.paragraph_format.space_after = Pt(0)
    r = lp4.add_run("Report Date: 2026-11-30  |  Market Anchor: 2026-11-27  |  [ANALYST NAME — REVIEW REQUIRED]")
    r.font.name = "Calibri"
    r.font.size = Pt(8.0)
    r.italic = True
    r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Rating Box on Right
    rp1 = c_right.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(2)
    r = rp1.add_run("RATING: HOLD")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.color.rgb = NAVY_RGB

    rp2 = c_right.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_after = Pt(2)
    r = rp2.add_run("12M Target: C$96.00 / US$67.00")
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = DARK_RGB

    rp3 = c_right.add_paragraph()
    rp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp3.paragraph_format.space_after = Pt(1)
    r = rp3.add_run("Spot (2026-11-27): C$93.55 / US$64.80")
    r.font.name = "Calibri"
    r.font.size = Pt(8.5)
    r.font.color.rgb = DARK_RGB

    rp4 = c_right.add_paragraph()
    rp4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp4.paragraph_format.space_after = Pt(0)
    r = rp4.add_run("Implied Return: +2.6% CAD / +3.4% USD\nTotal Return (incl. 2.8% Div): +5.4% / +6.3%")
    r.font.name = "Calibri"
    r.font.size = Pt(8.0)
    r.font.color.rgb = GREY_RGB

    # Key Snapshot Bar
    snap_headers = ["Market Cap", "Enterprise Value", "52W Range (TSX / NYSE)", "USD/CAD FX", "WACC / g", "Div Yield"]
    snap_vals = [[
        "C$107.8B / US$75.7B", "C$113.5B / US$79.6B", "C$57.95–112.80 / $42.09–80.25",
        "1.4245", "8.34% / 2.00%", "2.8% (C$2.64)"
    ]]
    add_styled_table(doc, snap_headers, snap_vals, font_size=7.6)

    # Headline Hook + 4 Quantified Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(4)
    p_hook.paragraph_format.space_after = Pt(3)
    rh = p_hook.add_run("Turnaround Delivered a Year Early, Now Priced for Mid-Cycle Perfection — Initiating at Hold (C$96 / US$67)")
    rh.bold = True
    rh.font.name = "Calibri"
    rh.font.size = Pt(11.0)
    rh.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Historic Turnaround Achieved Ahead of Plan:** Under CEO Rich Kruger, Suncor cut safety incidents 70%, pushed Oil Sands upgrader utilization to 99%, raised upstream output to 860 mbbls/d in FY2025, expanded refining nameplate capacity +10% to 511 mbbls/d (Jan 2026), and beat its 2024 Investor Day C$3.3B FFF and sub-US$45 WTI breakeven targets a full year early.",
        "**2026 Windfall Supercharges Cash Returns:** Powered by 9M 2026 WTI averaging US$83.60/bbl and Suncor's 5-2-2-1 refining crack surging to US$50.40/bbl (Q3: US$64.90/bbl), 9M 2026 AFFO hit C$16.06B. Management net debt (ex-leases) collapsed to C$1.75B, prompting a buyback ramp to C$750M/month (C$5.5B FY2026E), a +10% dividend hike to C$0.66/quarter, and a C$1.2B non-core offshore divestiture to Ithaca Energy.",
        "**Why Hold Today — Peak-Cycle Normalization Already Priced In:** Following a +61% rally off its 52-week low, SU.TO at C$93.55 (US$64.80; Nov 30 print US$65.74) already embeds mid-cycle perfection. Normalizing WTI to US$68–$70/bbl and cracks to US$29–$31/bbl yields FY2027E EBITDA of C$19.7B (down from C$29.1B FY2026E) and Free Funds Flow of C$10.0B.",
        "**Blended Valuation & Asymmetric Entry Framework:** Our blended 12M target of **C$96.00 (US$67.00)**—weighting 40% Perpetuity DCF (C$110.93), 20% Exit DCF (C$90.75 at 5.75x), 25% 10-Peer EV/EBITDA (C$88.17), and 15% Forward P/E (C$79.51)—implies +2.6% CAD / +3.4% USD upside (+5.4% / +6.3% total return). Bear/Base/Bull span C$37 / C$96 / C$162 (prob.-weighted C$97.75).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, glyph="■ ", font_size=8.1)

    # Compact Figure 1 Stock Chart on Page 1 (sized so full financial summary table fits cleanly on Page 1)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Suncor Energy (TSX: SU.TO) 2-Year Share Price vs. C$96.00 Target & Benchmarks",
        "Yahoo Finance (2024-11-27 to 2026-11-27)",
        width_in=4.05,
    )

    # Page 1 Compact Financial Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 7, 8, 9]
    p1_hdr = ["Financial Summary (CAD M, except /sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["WTI / 5-2-2-1 Crack (US$/bbl)", "$75.70 / $28.20", "$64.75 / $29.45", "$82.50 / $48.50", "$70.00 / $31.00", "$68.00 / $29.50"],
        ["Upstream Production (mboe/d)"] + [f"{ws_rev.cell(25, c).value:.1f}" for c in p1_cols],
        ["Consolidated Revenue (IFRS)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["IFRS EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(32, c).value) for c in p1_cols],
        ["Net Earnings (IFRS)"] + [fmt_m(ws_is.cell(23, c).value) for c in p1_cols],
        ["Diluted EPS (CAD/sh)"] + [fmt_ps(ws_is.cell(28, c).value) for c in p1_cols],
        ["Adjusted Funds From Operations (AFFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in p1_cols],
        ["Free Funds Flow (AFFO - CapEx)"] + [fmt_m(ws_cf.cell(24, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows, font_size=7.1, highlight_rows={3, 7},
        source="Suncor Form 40-F (FY24A-FY25A), Q3 2026 Form 6-K, & SU Financial Model (Base Case [ASSUMPTION] for FY26E-FY28E).",
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"
    toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    toc_note = doc.add_paragraph()
    tr = toc_note.add_run("(Table of Contents automatically populated on Word / LibreOffice PDF export.)")
    tr.italic = True
    tr.font.name = "Calibri"
    tr.font.size = Pt(8.0)
    tr.font.color.rgb = GREY_RGB

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & EXECUTIVE SUMMARY
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Key Debate", level=1)
    add_body_para(
        doc,
        "We initiate coverage on **Suncor Energy Inc. (NYSE: SU / TSX: SU.TO)** with a **Hold** rating and a **12-month Price Target of C$96.00 (US$67.00)**, representing **+2.6% CAD / +3.4% USD** price appreciation (**+5.4% / +6.3%** total return including the C$2.64/share annualized dividend). Suncor stands today as a fundamentally transformed enterprise compared to its 2021–2022 pre-activist trough: safety incidents have plunged 70%, Oil Sands upgrader utilization averaged a record 99% in FY2025, total upstream production climbed +114,500 bbls/d between FY2023 and FY2025, refining nameplate capacity expanded +10% to 511,000 bbls/d in January 2026, and management net debt (ex-leases) collapsed to just C$1,751 million at September 30, 2026.",
    )
    add_body_para(
        doc,
        "Yet institutional equity investing separates **great operational execution** from **asymmetric valuation entry points**. Between late 2025 and November 27, 2026, Suncor shares surged +61% from their 52-week intraday low (C$57.95 to C$93.55; US$42.09 to US$64.80) as 9M 2026 WTI averaged US$83.60/bbl and Suncor's custom 5-2-2-1 refining crack index exploded to US$50.40/bbl (peaking at US$64.90/bbl in Q3 2026 vs. US$29.45/bbl in FY2025). Our integrated 3-statement and DCF model—built natively in CAD IFRS with SBC 100% expensed, sustaining IFRS 16 lease renewals deducted (C$750M/yr), cash ARO reclamation deducted (C$500M/yr), and normalized mid-cycle US$68–$70/bbl WTI / US$29–$31/bbl cracks—derives a blended fair value of **C$96.49 (rounded C$96.00 / US$67.00)**. At current levels, Suncor offers a high-quality ~8.5%–9.0% mid-cycle Free Funds Flow yield and an attractive capital return machine, but limited multiple-expansion upside unless elevated 2026 commodity spreads persist structurally.",
    )

    add_section_heading(doc, "Four Core Pillars of Our Investment View", level=2)
    add_bullet(doc, "**Pillar 1 — Operational Renaissance & 2026–2028 Phase 2 Runway:** Delivering its 2024 Investor Day commitments (C$3.3B FFF expansion, US$10/bbl breakeven drop to ~US$43/bbl WTI) one year ahead of schedule proved that Rich Kruger's ExxonMobil/Imperial operating model took root. Phase 2 (March 2026 Investor Day) targets another +100,000 bbls/d upstream growth, +C$2.0B normalized FFF, and ~US$38/bbl WTI breakeven by 2028 via low-risk brownfield Firebag, Fort Hills North Pit, Syncrude Mildred Lake West, and 511k refining capacity creep.")
    add_bullet(doc, "**Pillar 2 — Unmatched Physical Integration & Post-TMX Differential Relief:** Upgrading ~65% of Oil Sands volumes into light sweet SCO (+US$4.95/bbl premium to WTI in 9M 2026) while feeding ~30% of crude directly into four advantaged inland refineries and 1,732 Petro-Canada retail sites buffers Suncor against WCS swings. Meanwhile, the May 2024 commissioning of the 590 mbbls/d TMX pipeline structurally compressed WCS-WTI discounts from -US$18.60/bbl (FY2023) to -US$11.10/bbl (FY2025) and -US$14.20/bbl (9M 2026).")
    add_bullet(doc, "**Pillar 3 — 100% Excess FFF Buyback Compounding & Portfolio Pruning:** Having retired 290 million shares (-20.1% of float) since YE2021, Suncor hiked monthly buybacks to C$750M/month in October 2026 (C$5.5B FY2026E) and agreed to sell 17,000 bbls/d of high-abandonment East Coast offshore stakes (Terra Nova / White Rose) to Ithaca Energy for C$1.2B cash (+C$350M contingent), shedding C$1.4B PV of ARO/lease liabilities and C$500M of 2027+ well compliance capital.")
    add_bullet(doc, "**Pillar 4 — Disciplined Mid-Cycle Valuation Guardrails (Why Hold, Not Buy):** Extrapolating Q3 2026's US$64.90/bbl crack spread or US$85.70/bbl WTI into perpetuity is a classic cyclical trap. As refining margins mean-revert in FY2027E–FY2028E and Suncor navigates its 2027 CEO handover (Rich Kruger → Peter Zebedee) plus long-term Pathways CCUS / Base Mine replacement capex, risk/reward is balanced at C$93.55. We would turn constructive Buyers on pullbacks below C$82 (US$58).")

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company 101: Business Model, Assets, Management & Industry", level=1)

    # Map Task 1 sections + inline charts
    sec_chart_map = {
        "1. Company Overview": [("chart_05_upstream_production_mix.png", "Figure 5 — Upstream Production Growth & Mix Shift (FY2022A–FY2031E)", "Form 40-F & SU Revenue Model")],
        "4. Products, Assets & Integrated Operations": [
            ("chart_06_oilsands_unit_cash_costs.png", "Figure 6 — Oil Sands Unit Cash Operating Cost Compression (C$/bbl)", "FY2025 MD&A p. 24 & Guidance"),
            ("chart_07_refining_throughput_utilization.png", "Figure 7 — Refining Network Throughput, Capacity Expansion (+10%) & Utilization", "FY2025 AIF & Q3 2026 ER"),
            ("chart_08_refinery_footprint_yields.png", "Figure 8 — Refinery-by-Refinery FY2025 Throughput & Yield Mix", "FY2025 AIF p. 10"),
            ("chart_09_reserves_2p_breakdown.png", "Figure 9 — NI 51-101 2P Oil Sands & E&P Reserves Breakdown (7.44B bbls)", "FY2025 AIF p. 16 (GLJ Report)"),
        ],
        "6. Industry Overview": [("chart_10_commodity_crack_deck.png", "Figure 10 — Benchmark WTI, 5-2-2-1 Crack & Post-TMX WCS-WTI Differential", "Form 40-F & Base Case Deck [ASSUMPTION]")],
    }

    for sec_key in [
        "1. Company Overview",
        "2. Company History",
        "3. Management Team & Corporate Governance",
        "4. Products, Assets & Integrated Operations",
        "5. Customers, Refining Footprint & Go-to-Market",
        "6. Industry Overview",
        "7. Competitive Landscape",
        "8. Market Opportunity & Strategic Runway",
    ]:
        if sec_key in res_secs:
            add_section_heading(doc, f"2.{sec_key}", level=2)
            render_md_lines(doc, res_secs[sec_key])
            for c_fn, c_cap, c_src in sec_chart_map.get(sec_key, []):
                add_chart(doc, c_fn, c_cap, c_src, width_in=5.75)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", level=1)

    add_section_heading(doc, "3.1 Historical Financial Performance & LTM Q3 2026 Inflection", level=2)
    add_body_para(
        doc,
        "Across FY2022A–FY2025A, Suncor demonstrated exceptional through-cycle earnings durability despite WTI crude falling -31% from US$94.25/bbl (FY2022) to US$64.75/bbl (FY2025). Operational execution offset commodity deflation: IFRS Gross Revenues stood at C$52,377M in FY2025 (vs. C$54,881M FY2024 and C$52,206M FY2023), while disciplined unit-cost compression and 99% upgrader utilization preserved C$15,944M of IFRS EBITDA (30.4% margin), C$12,783M of AFFO, and C$6,927M of Free Funds Flow. Entering 2026, Suncor's expanded 850k+ bbls/d upstream platform and 511k bbls/d refining complex collided with a sharp rebound in crude and distillate spreads: **9M 2026 Gross Revenues surged +39% YoY to C$55,248M**, pushing LTM Q3 2026A Gross Revenues to **C$67,981M**, LTM Net Operating Revenues to **C$62,897M**, LTM IFRS EBITDA to **C$24,400M** (inclusive of the non-cash C$1,080M Q3 E&P held-for-sale impairment), and LTM CFO to **C$18,207M**.",
    )
    add_chart(doc, "chart_02_revenue_growth.png", "Figure 2 — Consolidated IFRS Gross & Net Revenue Trajectory (FY2022A–FY2031E)", "Form 40-F & SU Financial Model [ASSUMPTION]", width_in=5.75)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 (Core #03) — Gross Revenue by Operating Segment & Product Stream", "Form 40-F Note 5/6 & Revenue Model", width_in=5.75)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 (Core #04) — Net Operating Revenues by Geography (Canada / U.S. / Foreign)", "Form 40-F Note 6 & Revenue Model", width_in=5.75)

    # Full Consolidated Income Statement Table (FY22A–FY31E, compact 9 cols: FY22A, FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY31E)
    t_cols = [2, 3, 4, 5, 6, 7, 8, 9, 12]
    t_hdrs = ["Income Statement (CAD M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY31E"]
    is_table_rows = [
        ["Consolidated Revenue (IFRS)"] + [fmt_m(ws_is.cell(5, c).value) for c in t_cols],
        ["Less: Royalties"] + [fmt_m(ws_is.cell(6, c).value) for c in t_cols],
        ["Operating Rev, Net of Royalties"] + [fmt_m(ws_is.cell(7, c).value) for c in t_cols],
        ["Other Income"] + [fmt_m(ws_is.cell(8, c).value) for c in t_cols],
        ["Purchases of Crude & Products"] + [fmt_m(ws_is.cell(10, c).value) for c in t_cols],
        ["OS&G (incl. 100% SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in t_cols],
        ["Transportation & Distribution"] + [fmt_m(ws_is.cell(12, c).value) for c in t_cols],
        ["DD&A and Impairment"] + [fmt_m(ws_is.cell(13, c).value) for c in t_cols],
        ["Operating Income (EBIT)"] + [fmt_m(ws_is.cell(17, c).value) for c in t_cols],
        ["  EBIT Margin (%)"] + [fmt_pct(ws_is.cell(18, c).value) for c in t_cols],
        ["Financing Expenses (Net)"] + [fmt_m(ws_is.cell(19, c).value) for c in t_cols],
        ["Earnings Before Tax (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in t_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(21, c).value) for c in t_cols],
        ["Net Earnings (IFRS)"] + [fmt_m(ws_is.cell(23, c).value) for c in t_cols],
        ["IFRS EBITDA (EBIT + DD&A)"] + [fmt_m(ws_is.cell(32, c).value) for c in t_cols],
        ["  EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(33, c).value) for c in t_cols],
        ["Diluted Shares (millions)"] + [f"{ws_is.cell(26, c).value:,.1f}" for c in t_cols],
        ["Diluted EPS (CAD/sh)"] + [fmt_ps(ws_is.cell(28, c).value) for c in t_cols],
        ["Dividends / Share (CAD)"] + [fmt_ps(ws_is.cell(29, c).value) for c in t_cols],
    ]
    add_styled_table(
        doc, t_hdrs, is_table_rows, font_size=6.8,
        highlight_rows={8, 13, 14, 17}, subhdr_rows={0, 2},
        caption="Table 1 — Consolidated IFRS Income Statement (FY2022A–FY2031E, Base Case)",
        source="Suncor Form 40-F (FY22A-FY25A), Q3 2026 Form 6-K (LTM), & SU_Financial_Model_2026-11-30.xlsx [ASSUMPTION for E].",
    )

    add_section_heading(doc, "3.2 Key Projection Assumptions (FY2026E–FY2031E Base Case [ASSUMPTION])", level=2)
    add_bullet(doc, "**Commodity & Refining Normalization:** FY2026E reflects 9M 2026 actuals plus Q4 spot run-rate (WTI US$82.50/bbl, 5-2-2-1 crack US$48.50/bbl). Thereafter, our Base Case normalizes WTI to **US$70.00/bbl in FY2027E** and **US$68.00/bbl in FY2028E–FY2031E**, WCS-WTI differentials to **-US$12.50/bbl** (post-TMX structural band), SYN-WTI to **+US$0.50–$1.00/bbl**, and 5-2-2-1 refining cracks to **US$31.00 (FY27E) → US$29.00 (FY29E–31E)** at a 1.40 USD/CAD exchange rate.")
    add_bullet(doc, "**Upstream Volume Growth & Ithaca Offshore Exit:** Oil Sands production expands organically from 774 mbbls/d (FY26E) to **882 mbbls/d by FY31E** (562k SCO + 320k bitumen) via Firebag well pads, Fort Hills North Pit ramp, and Syncrude Mildred Lake West. E&P steps down from 70 mbbls/d (FY26E) to **52 mbbls/d in FY27E** upon early-2027 closing of the 17k bbls/d Ithaca Energy offshore sale (receiving C$1,200M cash proceeds and derecognizing C$1,317M liabilities held for sale).")
    add_bullet(doc, "**Operating Cost Discipline & SBC Integrity:** Blended Oil Sands cash operating costs decline steadily from C$29.50/bbl (FY26E) to **C$27.00/bbl by FY30E–31E** on autonomous haulage and fixed-cost dilution. Total SBC (~3.7% of OS&G; ~97% cash-settled) remains 100% expensed inside OS&G and is never added back to EBIT or DCF UFCF.")
    add_bullet(doc, "**Capital Expenditures, IFRS 16 Leases & ARO:** Cash CapEx averages **C$5.85B–C$6.15B/yr** in FY27E–FY31E (incorporating ~C$3.2B sustaining capital, economic brownfield investments, and ~C$300M/yr decarbonization/Pathways spend). We explicitly model **C$750M/yr** of sustaining IFRS 16 lease renewals (vs. C$923M–C$963M actual FY24–FY25) and **C$500M/yr** of cash ARO reclamation settlements.")
    add_bullet(doc, "**Capital Allocation (100% Excess FFF to Buybacks):** Following the +10% dividend increase to C$0.66/quarter (C$2.64 FY27E, growing 5%/yr thereafter), Suncor allocates 100% of excess FFF to NCIB share repurchases (C$5.5B in FY26E; capped at TSX 10% NCIB ~C$7.0B/yr in FY27E–FY31E while preserving a C$3.5B+ cash buffer), shrinking ending basic shares from 1,193.5M (FY25A) to **795.1M by FY31E**.")

    add_chart(doc, "chart_11_ebitda_and_margins.png", "Figure 11 — IFRS EBITDA & Margin Evolution (SBC 100% Expensed)", "SU_Financial_Model_2026-11-30.xlsx (Income Statement Tab)", width_in=5.75)
    add_chart(doc, "chart_12_free_cash_flow.png", "Figure 12 — AFFO, Cash CapEx & Free Funds Flow Trajectory", "SU_Financial_Model_2026-11-30.xlsx (Cash Flow Statement Tab)", width_in=5.75)
    add_chart(doc, "chart_13_capital_returns_share_count.png", "Figure 13 — Shareholder Returns (Dividends + NCIB Buybacks) & Share Count Collapse", "SU_Financial_Model_2026-11-30.xlsx (CF & BS Tabs)", width_in=5.75)
    add_chart(doc, "chart_15_segment_affo_mix.png", "Figure 15 — Segment Pre-Tax AFFO Contribution (FY2022A–9M 2026A)", "Form 40-F & Q3 2026 Form 6-K MD&A", width_in=5.75)

    # Cash Flow & Balance Sheet Summary Table
    cf_hdrs = ["Cash Flow & Credit (CAD M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY31E"]
    cf_rows = [
        ["Adjusted Funds From Ops (AFFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in t_cols],
        ["Change in Operating NWC"] + [fmt_m(ws_cf.cell(15, c).value) for c in t_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(16, c).value) for c in t_cols],
        ["Capital Expenditures (Cash)"] + [fmt_m(ws_cf.cell(18, c).value) for c in t_cols],
        ["Free Funds Flow (AFFO - CapEx)"] + [fmt_m(ws_cf.cell(24, c).value) for c in t_cols],
        ["Share Repurchases (NCIB)"] + [fmt_m(ws_cf.cell(29, c).value) for c in t_cols],
        ["Common Dividends Paid"] + [fmt_m(ws_cf.cell(30, c).value) for c in t_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in t_cols],
        ["Total Gross Debt (incl. Leases)"] + [fmt_m(ws_bs.cell(44, c).value) for c in t_cols],
        ["Total Net Debt (incl. Leases)"] + [fmt_m(ws_bs.cell(47, c).value) for c in t_cols],
        ["Net Debt (incl. Leases) / EBITDA"] + [fmt_x(ws_bs.cell(48, c).value) for c in t_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(40, c).value) for c in t_cols],
        ["Balance Sheet Check (= 0.00)"] + [f"{ws_bs.cell(42, c).value:.2f}" for c in t_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, font_size=6.8,
        highlight_rows={2, 4, 9, 12},
        caption="Table 2 — Cash Flow, Capital Returns & Balance Sheet Leverage Summary (FY2022A–FY2031E)",
        source="Suncor Form 40-F, Q3 2026 Form 6-K, & SU_Financial_Model_2026-11-30.xlsx (Balance Check = 0.00 every period).",
    )
    add_chart(doc, "chart_16_net_debt_deleveraging.png", "Figure 16 — Net Debt De-Leveraging & Credit Profile (FY2022A–FY2031E)", "Balance Sheet Tab", width_in=5.75)
    add_chart(doc, "chart_17_debt_maturity_ladder.png", "Figure 17 — Long-Dated Senior Unsecured Debt Maturity Ladder (C$10.05B Gross)", "FY2025 Form 40-F Note 20", width_in=5.75)

    add_section_heading(doc, "3.3 Bear / Base / Bull Scenario Stress Testing", level=2)
    add_body_para(
        doc,
        "Using our workbook's single live `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`), we stress-tested Suncor across full-cycle commodity regimes while confirming `0.00` Balance Sheet integrity and positive liquidity (`Min Cash >= C$3.33B`, zero revolver draw even in Bear Case!) across all three cases:",
    )
    sc_hdrs = ["Scenario Metric (FY2027E / Terminal)", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"]
    sc_rows = [
        ["Long-Term WTI Crude (US$/bbl)", "$55.00", "$70.00 -> $68.00", "$85.00"],
        ["WCS-WTI Heavy Differential (US$/bbl)", "($16.00)", "($12.50)", "($10.00)"],
        ["Suncor 5-2-2-1 Refining Crack (US$/bbl)", "$22.00", "$31.00 -> $29.00", "$38.00 -> $35.00"],
        ["FY2027E Upstream Production (mboe/d)", "828.0", "867.0", "895.0"],
        ["FY2027E Cash CapEx (CAD M)", "C$4,950", "C$5,850", "C$5,800"],
        ["FY2027E IFRS EBITDA (CAD M)", "C$10,716", "C$19,732", "C$26,942"],
        ["FY2027E Free Funds Flow (CAD M)", "C$4,140", "C$10,047", "C$15,541"],
        ["FY2027E–FY2031E Avg Annual UFCF (CAD M)", "C$3,854", "C$9,026", "C$14,774"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA", "1.50% / 4.75x", "2.00% / 5.75x", "2.50% / 6.75x"],
        ["Implied Perpetuity DCF Price (CAD / USD)", "C$38.00 / US$26.68", "C$110.93 / US$77.88", "C$203.59 / US$142.92"],
        ["Blended 12M Target Price (CAD / USD)", "C$37.00 / US$26.00", "C$96.00 / US$67.00", "C$162.00 / US$114.00"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows, font_size=7.8, highlight_rows={5, 6, 10},
        caption="Table 3 — Bear / Base / Bull Scenario Operating & Valuation Comparison (Verified Live Model Runs)",
        source="SU_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary Tabs; BS Check = 0.00 all cases).",
    )
    add_chart(doc, "chart_14_scenarios_comparison.png", "Figure 14 — Bear / Base / Bull Operating Scenario Stress Test (FY2027E)", "Scenarios Tab", width_in=5.65)

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    add_section_heading(doc, "4.1 Cost of Capital (WACC — 8.34% CAD Gross Capitalization)", level=2)
    add_body_para(
        doc,
        "We discount Suncor's native CAD Unlevered Free Cash Flows at a currency-matched **8.34% CAD WACC** built on gross capitalization weights (`88.2% Equity / 11.8% Gross Debt + IFRS 16 Leases / 0.0% Preferred`). Our CAD risk-free rate is anchored to the **3.70% Canada 10-Year Government of Canada bond yield** (November 27–30, 2026), paired with a peer-adjusted through-cycle levered equity beta of **0.95x** (referencing Canadian oil sands peers `CNQ 0.91` and `IMO 0.92`, correcting for `SU`'s raw 5-year beta of `0.47` which was artificially depressed by 2022's counter-cyclical oil surge) and a **5.50% ERP**, yielding **Ke = 8.93%**. Pre-tax cost of debt of **5.25%** (~155 bps BBB+/Baa1 spread) taxed at Canada's **24.0% marginal statutory rate** yields **After-Tax Kd = 3.99%**.",
    )
    add_chart(doc, "chart_18_wacc_breakdown.png", "Figure 18 — Gross-Capitalization WACC Build (8.34% CAD)", "WACC Tab & Bank of Canada (2026-11-27)", width_in=5.65)

    add_section_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivities", level=2)
    add_body_para(
        doc,
        "Our 5-year explicit DCF (FY2027E–FY2031E, anchored post-2026 windfall) discounts mid-year annual UFCFs (`t - 0.5`) and mid-year Perpetuity Terminal Value (`N - 0.5 = 4.5`) at 8.34% WACC with a conservative **2.00% terminal growth rate (`g`)**. Explicit PV of UFCFs totals **C$37,462M** (28.1% of EV) and PV of Perpetuity TV totals **C$96,021M** (**71.9% of EV** — modestly above the 50%–70% mature-company diagnostic benchmark due to Suncor's 24-year 2P reserve life; we retain our fundamental assumptions untouched and cross-check rigorously via Exit Multiple DCF and Trading Comps). Deducting Q3 2026A Gross Debt & IFRS 16 Leases (**C$14,438M**) and East Tank Farm Partnership Liability (**C$353M**), and adding Q3 2026A Cash (**C$8,001M**) plus Net Assets Held for Sale for the early-2027 Ithaca offshore sale (**C$1,165M**), produces an **Implied Equity Value of C$127,858M**, or **C$110.93/sh (US$77.88/sh)** across 1,152.60M TSM diluted shares. On an Exit Multiple cross-check (**5.75x FY2031E EBITDA**, strictly discounted end-of-year at `(1 + WACC)^5.0`), implied fair value is **C$90.75/sh (US$63.71/sh)**.",
    )

    # DCF UFCF Table
    dcf_hdrs = ["DCF UFCF Build (CAD M)", "FY26E (Anchor)", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    dcf_cols = [2, 3, 4, 5, 6, 7]
    dcf_rows = [
        ["Consolidated Revenue (IFRS)"] + [fmt_m(ws_dcf.cell(27, c).value) for c in dcf_cols],
        ["Operating Income (EBIT — SBC Exp.)"] + [fmt_m(ws_dcf.cell(28, c).value) for c in dcf_cols],
        ["Less: Cash Taxes (24.0% Rate)"] + [fmt_m(-ws_dcf.cell(30, c).value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(31, c).value) for c in dcf_cols],
        ["Plus: DD&A"] + [fmt_m(ws_dcf.cell(32, c).value) for c in dcf_cols],
        ["Less: Cash CapEx"] + [fmt_m(-ws_dcf.cell(34, c).value) for c in dcf_cols],
        ["Less: Sustaining IFRS 16 Leases"] + [fmt_m(-ws_dcf.cell(35, c).value) for c in dcf_cols],
        ["Less: Cash ARO Settlements"] + [fmt_m(-ws_dcf.cell(36, c).value) for c in dcf_cols],
        ["Plus / (Less): Operating NWC CF"] + [fmt_m(ws_dcf.cell(37, c).value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(38, c).value) for c in dcf_cols],
        ["PV of Explicit UFCF (8.34% WACC)"] + ["—"] + [fmt_m(ws_dcf.cell(42, c).value) for c in dcf_cols[1:]],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows, font_size=7.5, highlight_rows={3, 9, 10},
        caption="Table 4 — 5-Year Unlevered Free Cash Flow Projection & Present Value (Base Case, CAD Millions)",
        source="SU_Financial_Model_2026-11-30.xlsx (DCF Tab, live cross-sheet links to 3-statement tabs).",
    )

    # 5x5 Sensitivity Matrix Table (WACC x g)
    s_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(81, c).value * 100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(82, 87):
        s_rows.append([f"{ws_dcf.cell(r, 2).value * 100:.2f}%"] + [fmt_ps(ws_dcf.cell(r, c).value) for c in range(3, 8)])
    add_styled_table(
        doc, s_hdrs, s_rows, font_size=8.0, highlight_rows={2},
        caption="Table 5 — Perpetuity DCF 5×5 Sensitivity Matrix: WACC vs. Terminal Growth Rate (CAD / Share)",
        source="SU_Financial_Model_2026-11-30.xlsx (DCF Tab live SUMPRODUCT Grid; center cell = C$110.93).",
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19 (Core #28) — Perpetuity DCF 5×5 Sensitivity Heatmap (CAD / Share)", "DCF Tab Live SUMPRODUCT Grid", width_in=5.55)
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 20 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge", "DCF Tab (CAD Billions)", width_in=5.75)

    add_section_heading(doc, "4.3 Comparable Company Analysis (10-Peer Group)", level=2)
    add_body_para(
        doc,
        "We benchmark Suncor against 10 North American and global integrated energy, oil sands, and refining peers—all strictly currency-normalized into USD millions via `CAD=X = 1.4245` (eliminating vendor CAD/USD discrepancies across Canadian IFRS filers `SU`, `CNQ`, `CVE`, and `IMO`). On trailing LTM figures boosted by 2026's crack spike, Suncor trades at **4.7x LTM EV/EBITDA** versus the **5.4x 10-peer median** and **6.7x Canadian Oil Sands peer median** (`CNQ 6.7x`, `CVE 4.4x`, `IMO 7.9x`). However, on normalized **FY2027E EBITDA (C$19,732M)** and **FY2027E Diluted EPS (C$8.20)** at US$70 WTI / US$31 crack, Suncor trades at **5.7x forward EV/EBITDA** and **11.4x forward P/E**—squarely inline with global and Canadian peers.",
    )

    comp_hdrs = ["Company (Ticker)", "Mkt Cap ($B)", "EV ($B)", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E", "Div Yld"]
    comp_rows = []
    for r in range(8, 18):
        comp_rows.append([
            ws_comps.cell(r, 1).value,
            f"${ws_comps.cell(r, 4).value / 1000:.1f}B",
            f"${ws_comps.cell(r, 7).value / 1000:.1f}B",
            fmt_pct(ws_comps.cell(r, 10).value),
            fmt_x(ws_comps.cell(r, 11).value),
            fmt_x(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value),
            fmt_pct(ws_comps.cell(r, 14).value),
        ])
    for r, lbl in [(19, "Maximum"), (20, "75th Percentile"), (21, "Median (All 10 Peers)"), (22, "25th Percentile"), (23, "Minimum"), (24, "Median — Canadian Peers (CNQ/CVE/IMO)"), (26, "Suncor Energy (SU — Model Ref.)")]:
        mc_txt = f"${ws_comps.cell(r, 4).value / 1000:.1f}B" if r == 26 else "—"
        ev_txt = f"${ws_comps.cell(r, 7).value / 1000:.1f}B" if r == 26 else "—"
        comp_rows.append([
            lbl, mc_txt, ev_txt,
            fmt_pct(ws_comps.cell(r, 10).value),
            fmt_x(ws_comps.cell(r, 11).value),
            fmt_x(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value),
            fmt_pct(ws_comps.cell(r, 14).value),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows, font_size=7.3,
        highlight_rows={12, 16}, subhdr_rows={15},
        caption="Table 6 — Comparable Company Valuation Summary (10 Peers, Currency-Normalized USD as of 2026-11-27)",
        source="Yahoo Finance (2026-11-27 close) & SU_Financial_Model_2026-11-30.xlsx (Comparable Companies Tab; CAD=X 1.4245).",
    )
    add_chart(doc, "chart_30_comps_margin_vs_multiple.png", "Figure 21 — Peer Positioning Scatter: EBITDA Margin vs. LTM EV/EBITDA", "Comparable Companies Tab", width_in=5.65)
    add_chart(doc, "chart_31_peer_multiples_bar.png", "Figure 22 — Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)", "Comparable Companies Tab", width_in=5.75)

    add_section_heading(doc, "4.4 Valuation Reconciliation, Football Field & Final Rating", level=2)
    val_hdrs = ["Methodology", "Low (CAD)", "Base (CAD)", "High (CAD)", "Weight", "Weighted (CAD)", "Base (USD)"]
    val_rows = []
    for r in range(6, 13):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_ps(ws_val.cell(r, 2).value) if isinstance(ws_val.cell(r, 2).value, (int, float)) else "—",
            fmt_ps(ws_val.cell(r, 3).value),
            fmt_ps(ws_val.cell(r, 4).value) if isinstance(ws_val.cell(r, 4).value, (int, float)) else "—",
            fmt_pct(ws_val.cell(r, 5).value) if isinstance(ws_val.cell(r, 5).value, (int, float)) else str(ws_val.cell(r, 5).value),
            fmt_ps(ws_val.cell(r, 6).value),
            fmt_ps(ws_val.cell(r, 7).value, prefix="US$"),
        ])
    add_styled_table(
        doc, val_hdrs, val_rows, font_size=7.6,
        highlight_rows={6}, subhdr_rows={5},
        caption="Table 7 — Multi-Methodology Valuation Summary & Blended 12-Month Target Price (C$96.00 / US$67.00)",
        source="SU_Financial_Model_2026-11-30.xlsx (Valuation Summary Tab; CAD=X 1.4245; Precedent M&A = 0% weight).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 23 (Core #32) — Suncor Energy Valuation Football Field (CAD / Share)", "Valuation Summary & Comps Tabs", width_in=5.8)
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 24 — Bear / Base / Bull & Probability-Weighted Target Prices (CAD & USD)", "Valuation Summary Tab (Prob.-Weighted: C$97.75 / US$68.62)", width_in=5.65)

    # ==========================================================================
    # SECTION 5: CATALYSTS & RISK ASSESSMENT
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. Catalysts & Comprehensive Risk Assessment", level=1)
    add_section_heading(doc, "5.1 Upcoming 12-Month Catalysts", level=2)
    cats = [
        "**January 4, 2027 — Incoming CFO Max Chan Assumes Role:** Former Enbridge SVP Treasury & Liquids Pipelines reinforces capital-allocation and egress discipline ahead of the 2027 CEO transition.",
        "**Early Q1 2027 — Ithaca Energy Offshore Divestiture Closing:** Receipt of C$1.2B cash proceeds and transfer of C$1.4B PV offshore ARO/lease liabilities to Ithaca Energy, adding incremental dry powder for NCIB buybacks.",
        "**February 2027 — Q4/FY2026 Earnings & 2027 NCIB Renewal:** Confirmation of ~C$5.5B full-year 2026 share repurchases, Q4 2026 windfall cash flows, and 2027 monthly buyback pacing.",
        "**Mid-2027 — CEO Succession (Rich Kruger → Peter Zebedee) & Pathways CCUS Policy Update:** Formal leadership transition alongside prospective federal-Alberta Carbon Contracts for Difference (CCfD) decisions under the Major Projects Office framework.",
        "**Q2–Q3 2027 — Refining Crack Spread Normalization Test:** Real-time test of global distillate tightness and Suncor's ability to capture >96% of 5-2-2-1 margins across its expanded 511 mbbls/d refining network.",
    ]
    for c_txt in cats:
        add_bullet(doc, c_txt, glyph="■ ")

    add_section_heading(doc, "5.2 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    if "9. Risk Assessment" in res_secs:
        render_md_lines(doc, res_secs["9. Risk Assessment"])

    # ==========================================================================
    # APPENDICES (A: EXTENDED BALANCE SHEET, B: DATA SOURCES, C: DISCLOSURES)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Extended Consolidated Balance Sheet (FY2022A–FY2031E)", level=1)
    bs_hdrs = ["Balance Sheet (CAD M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY31E"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in t_cols],
        ["Accounts Receivable"] + [fmt_m(ws_bs.cell(7, c).value) for c in t_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in t_cols],
        ["Assets Held for Sale"] + [fmt_m(ws_bs.cell(10, c).value) for c in t_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in t_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in t_cols],
        ["Goodwill & Intangibles"] + [fmt_m(ws_bs.cell(16, c).value) for c in t_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(19, c).value) for c in t_cols],
        ["Current Debt & Leases"] + [fmt_m(ws_bs.cell(22, c).value + ws_bs.cell(23, c).value) for c in t_cols],
        ["Accounts Payable & Accrued"] + [fmt_m(ws_bs.cell(24, c).value) for c in t_cols],
        ["Liabilities Held for Sale"] + [fmt_m(ws_bs.cell(27, c).value) for c in t_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in t_cols],
        ["Long-Term Debt"] + [fmt_m(ws_bs.cell(29, c).value) for c in t_cols],
        ["Long-Term Lease Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in t_cols],
        ["Long-Term Provisions (ARO)"] + [fmt_m(ws_bs.cell(32, c).value) for c in t_cols],
        ["Deferred Income Tax Liabilities"] + [fmt_m(ws_bs.cell(33, c).value) for c in t_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(35, c).value) for c in t_cols],
        ["TOTAL SHAREHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(40, c).value) for c in t_cols],
        ["Balance Check (Assets - L - E)"] + [f"{ws_bs.cell(42, c).value:.2f}" for c in t_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, font_size=6.8,
        highlight_rows={7, 16, 17, 18}, subhdr_rows={4, 11},
        source="Suncor Form 40-F (FY22A-FY25A), Q3 2026 Form 6-K, & SU_Financial_Model_2026-11-30.xlsx (Balance Sheet Tab).",
    )

    add_section_heading(doc, "Appendix B: Data Sources & Primary Regulatory Filings", level=1)
    src_links = [
        ("Suncor Energy Inc. FY2025 Form 40-F — Annual Information Form (Ex. 99.1, filed 2026-02-26)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926020411/su-20251231xex99d1.htm"),
        ("Suncor Energy Inc. FY2025 Form 40-F — Audited Consolidated Financial Statements (Ex. 99.2, filed 2026-02-26)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926020411/su-20251231xex99d2.htm"),
        ("Suncor Energy Inc. FY2025 Form 40-F — Management's Discussion & Analysis (Ex. 99.3, filed 2026-02-26)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926020411/su-20251231xex99d3.htm"),
        ("Suncor Energy Inc. FY2023 Form 40-F — Audited Financial Statements & MD&A (filed 2024-03-22)", "https://www.sec.gov/Archives/edgar/data/311337/000155837024003724/su-20231231xex99d2.htm"),
        ("Suncor Energy Inc. Q3 2026 Form 6-K — Earnings Release (filed 2026-11-04)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926122236/su-ex99d1.htm"),
        ("Suncor Energy Inc. Q3 2026 Form 6-K — MD&A (filed 2026-11-04)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926122233/su-ex99d1.htm"),
        ("Suncor Energy Inc. Q3 2026 Form 6-K — Unaudited Condensed Interim Financial Statements (filed 2026-11-04)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926122233/su-ex99d2.htm"),
        ("Suncor Energy Inc. Form 6-K — CFO Appointment & 2027 CEO Succession (filed 2026-11-23)", "https://www.sec.gov/Archives/edgar/data/311337/000110465926131149/tm2630499d1_ex99-1.htm"),
        ("Suncor Energy Inc. Form 6-K — 2026 Corporate Guidance (filed 2025-12-11)", "https://www.sec.gov/Archives/edgar/data/311337/000110465925120163/tm2533269d1_ex99-1.htm"),
        ("Suncor Energy Inc. 2026 Investor Day Presentation (2026-03-31)", "https://www.suncor.com/-/media/project/suncor/files/investor-centre/investor-day-march-2026/2026-03-31-investor-day-presentation-en.pdf"),
    ]
    for label, url in src_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        add_hyperlink(p, label, url)
    add_body_para(doc, "Market prices, peer multiples, FX rates (`CAD=X = 1.4245`), commodity benchmarks (`CL=F`, `BZ=F`), and sovereign yields (`Canada 10Y GoC = 3.70%`) are anchored to 2026-11-27 closing data via Yahoo Finance and Bank of Canada / Trading Economics.", font_size=8.5)

    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)", level=1)
    disc_paras = [
        "**DRAFT STATUS — INTERNAL REVIEW ONLY:** This initiating coverage draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) was generated as a structured research work-product for internal institutional analyst review and supervisory sign-off. It has NOT been approved for external client distribution, publication, or solicitation.",
        "**NOT INVESTMENT ADVICE:** Nothing in this document constitutes personalized investment advice, a recommendation, or an offer to buy or sell any security (including Suncor Energy Inc., NYSE: SU / TSX: SU.TO). All investment decisions carry substantial risk of capital loss, particularly in cyclical commodity and energy equities.",
        "**ACCOUNTING, ASSUMPTION & VALUATION METHODOLOGY DISCLOSURE:** Historical actuals are extracted from Suncor Energy Inc.'s audited IFRS Form 40-F and unaudited Form 6-K SEC filings (native CAD millions). All forward projections, commodity price decks, WACC inputs, and scenario weightings represent explicit analyst estimates (`[ASSUMPTION]`). Stock-Based Compensation (~97% cash-settled) is strictly expensed in IFRS EBIT and DCF UFCF. All IFRS 16 lease liabilities (C$4,686M) are included in Gross Debt alongside C$750M/yr sustaining lease renewals and C$500M/yr cash ARO reclamation outflows in DCF UFCF. Terminal Value represents 71.9% of Perpetuity EV (above the 50%–70% mature-company diagnostic band); fundamental assumptions were not altered to suppress this disclosure and were cross-checked via Exit Multiple DCF (C$90.75) and 10-Peer Trading Comps (C$88.17).",
        "**STANDARDIZED RATING DEFINITIONS:** Buy (`>= +15.0%` expected 12M price return); Hold (`-10.0%` to `+15.0%`); Sell (`<= -10.0%`).",
    ]
    for dp in disc_paras:
        add_body_para(doc, dp, font_size=8.5)

    # Mandatory Review Sign-Off Table
    sign_hdrs = ["Role", "Status / Attribution", "Date"]
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
        ["Supervisory Research Review", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"],
        ["Compliance / Disclosures Check", "DRAFT — INTERNAL REVIEW ONLY (NOT FOR PUBLICATION)", "2026-11-30"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, font_size=8.0, highlight_rows={2})

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
