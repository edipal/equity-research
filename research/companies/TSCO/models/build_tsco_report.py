#!/usr/bin/env python3
"""
Task 5 Institutional Report Assembly Script (.docx)
Company: Tractor Supply Company (NASDAQ: TSCO)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Reads reconciled cached data directly from TSCO_Financial_Model_2026-11-30.xlsx,
model_snapshot.json, Task 1 Research Document, Task 3 Valuation Analysis, and Task 4 PNG charts.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

TSCO_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/TSCO")
DATA_DIR = TSCO_DIR / "data"
CHARTS_DIR = TSCO_DIR / "reports" / "charts"
RESEARCH_MD = TSCO_DIR / "reports" / "TSCO_Research_Document_2026-11-30.md"
VALUATION_MD = TSCO_DIR / "reports" / "TSCO_Valuation_Analysis_2026-11-30.md"
OUT_DOCX = TSCO_DIR / "reports" / "TSCO_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x27, 0x67, 0x2E)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
hl = snap["headline"]


# ==============================================================================
# DOCX XML & FORMATTING HELPERS
# ==============================================================================
def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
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
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, u])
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


def add_styled_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_rich_paragraph(doc: Document, text: str, font_size: float = 9.5, space_after: float = 4.5, bullet: bool = False):
    """Parse inline **bold**, *italic*, and code cleanly — ZERO raw markdown tokens left!"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if bullet:
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        r0 = p.add_run("■ ")
        r0.font.name = "Calibri"
        r0.font.size = Pt(font_size - 0.5)
        r0.font.color.rgb = NAVY_RGB

    # Clean backticks
    clean = text.replace("`", "")
    # Split on **bold** first, then *italic*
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
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = DARK_RGB
    return p


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_c = p_cap.add_run(caption)
    r_c.font.name = "Calibri"
    r_c.font.size = Pt(9.5)
    r_c.font.bold = True
    r_c.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    r_s = p_src.add_run(f"Source: {source}")
    r_s.font.name = "Calibri"
    r_s.font.size = Pt(8.0)
    r_s.font.italic = True
    r_s.font.color.rgb = GREY_RGB


def add_data_table(
    doc: Document, headers: list[str], rows: list[list[str]],
    col_widths: list[float] | None = None, bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None, font_size: float = 8.0,
    caption: str | None = None, source: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.5)
        rc.font.bold = True
        rc.font.color.rgb = NAVY_RGB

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
        set_cell_margins(cell, top=40, bottom=40, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_b = i in bold_rows
        is_h = i in highlight_rows
        bg = TOTAL_HEX if is_h else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b or is_h
            r.font.color.rgb = NAVY_RGB if is_h else DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GREY_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file by '## ' headings into {heading: [lines]}."""
    text = md_path.read_text(encoding="utf-8")
    sections: dict[str, list[str]] = {}
    cur = "_header"
    sections[cur] = []
    for ln in text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], font_size: float = 9.5) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_styled_heading(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("*", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                for r_idx, tln in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tln.strip("|").split("|")]
                    if any(c.startswith("**") for c in cells):
                        b_rows.add(r_idx)
                    body.append([c.replace("**", "").replace("*", "").replace("`", "") for c in cells])
                add_data_table(doc, hdrs, body, bold_rows=b_rows, font_size=7.8)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_rich_paragraph(doc, ln[2:].strip(), font_size=font_size, space_after=3.5, bullet=True)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_rich_paragraph(doc, ln, font_size=font_size, space_after=3.5, bullet=False)
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.italic = True
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        add_rich_paragraph(doc, ln, font_size=font_size, space_after=4.5)
        i += 1


# ==============================================================================
# BUILD FULL INITIATING COVERAGE REPORT
# ==============================================================================
def build_report() -> None:
    doc = Document()

    # Configure Page Margins (0.65" left/right, 0.55" top/bottom -> 7.2" usable width, dense institutional layout!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = False

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header & Footer (Draft Banner + Page X of Y)
    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Tractor Supply Company (NASDAQ: TSCO) | Initiating Coverage | 2026-11-30")
    rh.font.name = "Calibri"
    rh.font.size = Pt(7.5)
    rh.font.italic = True
    rh.font.color.rgb = GREY_RGB

    ftr_p = sec.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rf1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
    rf1.font.name = "Calibri"
    rf1.font.size = Pt(7.5)
    rf1.font.color.rgb = GREY_RGB
    r_pg = ftr_p.add_run()
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(7.5)
    r_pg.font.color.rgb = GREY_RGB
    add_field(r_pg, "PAGE")
    rf2 = ftr_p.add_run(" of ")
    rf2.font.name = "Calibri"
    rf2.font.size = Pt(7.5)
    rf2.font.color.rgb = GREY_RGB
    r_num = ftr_p.add_run()
    r_num.font.name = "Calibri"
    r_num.font.size = Pt(7.5)
    r_num.font.color.rgb = GREY_RGB
    add_field(r_num, "NUMPAGES")

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET (DENSE 1-PAGE LAYOUT)
    # ==========================================================================
    # Top Draft Banner Bar
    t_ban = doc.add_table(rows=2, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_ban)
    c_draft = t_ban.rows[0].cells[0]
    set_cell_bg(c_draft, RED_HEX)
    set_cell_margins(c_draft, top=25, bottom=25, left=70, right=70)
    p_d = c_draft.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_after = Pt(0)
    rd = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"
    rd.font.size = Pt(8.5)
    rd.font.bold = True
    rd.font.color.rgb = WHITE_RGB

    c_hdr = t_ban.rows[1].cells[0]
    set_cell_bg(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=55, bottom=55, left=90, right=90)
    p_h = c_hdr.paragraphs[0]
    p_h.paragraph_format.space_after = Pt(1)
    rh1 = p_h.add_run("INITIATING COVERAGE  |  TRACTOR SUPPLY COMPANY (NASDAQ: TSCO)")
    rh1.font.name = "Calibri"
    rh1.font.size = Pt(13.5)
    rh1.font.bold = True
    rh1.font.color.rgb = WHITE_RGB
    p_h2 = c_hdr.add_paragraph()
    p_h2.paragraph_format.space_after = Pt(0)
    rh2 = p_h2.add_run("U.S. Hardlines & Rural Lifestyle Retail  |  Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  SEC CIK: 0000916365")
    rh2.font.name = "Calibri"
    rh2.font.size = Pt(8.5)
    rh2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    for row in t_ban.rows:
        row.cells[0].width = Inches(7.2)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(2)

    # Top 2-Column Grid: Left (Rating Box + Analyst Block), Right (Figure 1 Stock Chart)
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_top.autofit = False
    remove_table_borders(t_top)
    c_left, c_right = t_top.rows[0].cells[0], t_top.rows[0].cells[1]
    c_left.width = Inches(2.85)
    c_right.width = Inches(4.35)
    set_cell_bg(c_left, ZEBRA_HEX)
    set_cell_margins(c_left, top=35, bottom=35, left=65, right=55)
    set_cell_margins(c_right, top=10, bottom=10, left=35, right=0)

    # Left Rating Box
    p_rat = c_left.paragraphs[0]
    p_rat.paragraph_format.space_after = Pt(2)
    rr1 = p_rat.add_run("RATING: ")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(10.5)
    rr1.font.bold = True
    rr1.font.color.rgb = NAVY_RGB
    rr2 = p_rat.add_run("BUY")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(12.5)
    rr2.font.bold = True
    rr2.font.color.rgb = GREEN_RGB

    kv_items = [
        ("Price (2026-11-27):", f"${hl['current_price']:.2f}"),
        ("12M Price Target:", f"${hl['target_rounded']:.2f} (+{hl['implied_return']*100:.1f}%)"),
        ("Total Return (incl. 2.4% Div):", "+19.9%"),
        ("52-Week Range:", hl["week52_range"]),
        ("Market Cap (Diluted):", f"${hl['market_cap']/1000:.2f}B ({hl['diluted_shares']:.1f}M sh)"),
        ("Enterprise Value (ex-Leases):", f"${hl['ev']/1000:.2f}B"),
        ("Net Corp. Debt / EBITDA:", "1.15x (ex-$4.43B Op. Leases)"),
        ("Bear / Base / Bull:", "$33.12 / $46.54 / $57.89"),
        ("WACC / Term. g / Exit:", "8.00% / 2.50% / 12.5x"),
    ]
    for k, v in kv_items:
        pk = c_left.add_paragraph()
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(1.0)
        rk = pk.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.1)
        rk.font.bold = True
        rk.font.color.rgb = NAVY_RGB
        rv = pk.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.1)
        rv.font.bold = ("Target" in k)
        rv.font.color.rgb = DARK_RGB

    p_an = c_left.add_paragraph()
    p_an.paragraph_format.space_before = Pt(3)
    p_an.paragraph_format.space_after = Pt(0)
    ra = p_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.5)
    ra.font.italic = True
    ra.font.color.rgb = GREY_RGB

    # Right: Figure 1 Stock Chart
    p_f1 = c_right.paragraphs[0]
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_after = Pt(0)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.02))

    # Thesis Headline Bar
    t_bar = doc.add_table(rows=1, cols=1)
    t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_bar)
    cb = t_bar.rows[0].cells[0]
    cb.width = Inches(7.2)
    set_cell_bg(cb, SUBHDR_HEX)
    set_cell_margins(cb, top=28, bottom=28, left=75, right=75)
    pb = cb.paragraphs[0]
    pb.paragraph_format.space_after = Pt(0)
    rb = pb.add_run("INITIATING COVERAGE — BUY ($47.00 PT, +17.5%)  |  QUALITY RURAL LEADER AT COMP & MARGIN INFLECTION")
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.3)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB

    # 4 Quantified Tear-Sheet Bullets
    bullets_p1 = [
        "**Initiate at BUY ($47.00 Target, +17.5% upside; ~+19.9% total return) as cyclical reset creates compelling entry.** TSCO shares have pulled back ~29% from their 52-week high ($56.28 to $40.01) amid soft FY2026 rural discretionary demand, price-value investments, and a $71.7M Petsense restructuring charge. At 10.8x FY2027E EV/EBITDA (ex-ASC 842 leases) and 18.0x FY2027E GAAP EPS ($2.22)—a 20%+ discount to core hardlines peers—the market prices in permanent margin erosion despite early Q3/October 2026 comp inflection (+0.4% Q3 comp; positive October comps & traffic).",
        "**C.U.E. consumables moat (~44% of sales) and 41M+ Neighbor's Club members anchor unrivaled rural traffic durability.** Operating 2,486 Tractor Supply stores across 49 states with 714 stores of whitespace toward its 3,200 U.S. store TAM, TSCO dominates a fragmented $225B market (~7.1% share). Roughly 80% of sales flow through Neighbor's Club and ~75% of fast-growing digital orders (+16% YoY in Q3 2026) are fulfilled from local stores, insulating bulky feed and farm goods from parcel e-commerce disruption.",
        "**Self-help margin recovery and capital-light pet healthcare pivot unlock FY2027E–FY2030E FCF inflection [ASSUMPTION].** After decisively closing 74 unprofitable Petsense stores, TSCO is scaling higher-ROIC pet healthcare via Allivet ($139.9M net) and VIP Petcare ($129.8M net; May 2026), while >$50M vendor cost savings, >$75M SG&A cuts through FY2028, and the Q4 2026 Nampa, Idaho DC lift GAAP operating margin from 8.2% (FY26E) to 9.1% (FY27E) and 10.1% (FY30E) as net-of-SLB FCF rises to $1.16B+ in FY2027E.",
        "**Valuation supported by 70% DCF / 30% Comps blend ($46.54 raw -> $47.00 PT); key risks center on FY2027 tariff lap and comps.** Our 8.00% gross-debt WACC DCF yields $44.08/sh (Perpetuity g=2.50%, EOY t=5.0) and $50.05/sh (12.5x Exit EBITDA), cross-checked by 13.0x FY27E EV/EBITDA ($48.81) and 21.5x FY27E P/E ($47.82). Downside risks ($33.12 Bear Case) include lapping ~$100M of FY2026 tariff benefits, prolonged rural consumer weakness (<+1.5% comps), and Chewy/Walmart pet price competition.",
    ]
    for btxt in bullets_p1:
        add_rich_paragraph(doc, btxt, font_size=8.1, space_after=2.0, bullet=True)

    # Bottom Page 1 Summary Financials & Valuation Table (FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E)
    is_d = snap["income_statement"]
    cf_d = snap["cash_flow"]
    bs_d = snap["balance_sheet"]
    p1_cols = [2, 3, 4, 5, 6, 7]  # FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial & Valuation Summary ($M, ex-EPS)", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E"]
    px = hl["current_price"]
    ev_cur = hl["ev"]
    p1_rows = [
        ["Net Sales ($M)"] + [f"${is_d['rev'][i]:,.1f}" for i in p1_cols],
        ["Net Sales Growth (%)"] + [f"{is_d['rev_g'][i]*100:+.1f}%" for i in p1_cols],
        ["Gross Margin (%)"] + [f"{is_d['gm'][i]*100:.1f}%" for i in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [f"${is_d['ebit'][i]:,.1f}" for i in p1_cols],
        ["GAAP Operating Margin (%)"] + [f"{is_d['ebitm'][i]*100:.1f}%" for i in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [f"${is_d['ebitda'][i]:,.1f}" for i in p1_cols],
        ["GAAP Diluted EPS ($, Post-5:1 Split)"] + [f"${is_d['eps'][i]:.2f}" for i in p1_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $)"] + [f"${is_d['adj_eps'][i]:.2f}" for i in p1_cols],
        ["Levered FCF Net of SLB ($M)"] + [f"${cf_d['fcf_net_slb'][i]:,.1f}" for i in p1_cols],
        ["P / E (GAAP EPS @ $40.01)"] + [f"{px/is_d['eps'][i]:.1f}x" for i in p1_cols],
        ["EV / EBITDA (ex-Op. Leases @ $40.01)"] + [f"{ev_cur/is_d['ebitda'][i]:.1f}x" for i in p1_cols],
    ]
    add_data_table(
        doc, p1_hdr, p1_rows,
        col_widths=[2.52, 0.78, 0.78, 0.78, 0.78, 0.78, 0.78],
        bold_rows={0, 3, 6, 9, 10}, highlight_rows={6}, font_size=7.3,
        source="TSCO FY2025 10-K (2026-02-19), Q3 FY2026 10-Q (2026-11-05), Yahoo Finance (2026-11-27), internal draft model [ASSUMPTION] for FY26E–FY28E.",
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_before = Pt(6)
    rt = p_toc_note.add_run(
        "Report Architecture: Page 1 Initiating Coverage Tear Sheet  |  Section 1: Investment Thesis & Risks  |  "
        "Section 2: Company 101 (Overview, History, Management, Products, Customers, Industry, Competition, TAM)  |  "
        "Section 3: Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios  |  "
        "Section 4: Multi-Methodology Valuation Analysis (WACC, DCF, Comps, Football Field)  |  "
        "Appendix A: Full 10-Period Model Tables  |  Appendix B: Data Sources & References  |  Appendix C: Disclosures & Important Disclaimers."
    )
    rt.font.name = "Calibri"
    rt.font.size = Pt(8.8)
    rt.font.italic = True
    rt.font.color.rgb = GREY_RGB

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)

    add_styled_heading(doc, "1.1 Core Investment Thesis — BUY ($47.00 Target, +17.5% Price Upside)", level=2)
    add_rich_paragraph(
        doc,
        "We initiate coverage of **Tractor Supply Company (NASDAQ: TSCO)** with a **BUY** rating and a 12-month Price Target of **$47.00** (blended raw value $46.54), implying **+17.5% share-price upside** from the November 27, 2026 close of **$40.01** (and **~+19.9% total return** including its 2.4% dividend yield). Following a 29% stock pullback from its 52-week high of $56.28 triggered by soft FY2026 discretionary rural spending, freight/tariff noise, and a $71.7M Petsense restructuring charge, TSCO trades at **10.8x FY2027E EV/EBITDA** (ex-ASC 842 operating leases) and **18.0x FY2027E GAAP EPS ($2.22)**—a wide discount to both its own historical valuation and the 15.8x core hardlines peer median.",
    )
    thesis_pillars = [
        "**Pillar 1 — Needs-Based C.U.E. Moat & 41M+ Neighbor's Club Flywheel:** Livestock, Equine & Agriculture (27% of FY25 sales; 29% 9M 26) and Companion Animal (24%) account for over half of revenue, anchored by high-frequency Consumable, Usable, and Edible (C.U.E.) products (~44% of sales). Over 41 million Neighbor's Club loyalty members drive ~80% of revenue, while store-fulfilled omnichannel (~75% of digital orders, up +16% YoY in Q3 2026) neutralizes parcel shipping competition on heavy rural goods.",
        "**Pillar 2 — 714-Store U.S. Expansion Runway & High-ROIC Pet Healthcare Pivot:** Ending Q3 FY2026 at 2,486 Tractor Supply stores across 49 states vs. a 3,200-store U.S. TAM provides roughly eight years of visible unit expansion (~90 stores/yr in FY27E–FY30E [ASSUMPTION]). Decisively pruning 74 unprofitable Petsense stores frees capital for higher-return pet healthcare (Allivet Pet Rx + VIP Petcare mobile clinics) and B2B Direct Sales, each targeting $1B in long-term revenue.",
        "**Pillar 3 — Tangible Self-Help Margin Recovery & Free Cash Flow Inflection [ASSUMPTION]:** Management has articulated concrete FY2027–FY2028 margin levers—>$50M in vendor cost renegotiations, >$75M in SG&A savings, Nampa, Idaho DC freight efficiencies beginning Q4 2026, and a ~2% comp threshold for operating margin break-even. In our Base Case, GAAP operating margin recovers from an 8.2% FY2026E trough to 9.1% in FY2027E and 10.1% by FY2030E, while gross CapEx moderates from 5.8% (FY25A) to 4.1%–4.6%, propelling Levered FCF (net of sale-leasebacks) from $876M (FY26E) to $1,160M (FY27E) and $1,573M (FY30E).",
        "**Pillar 4 — Conservative Balance Sheet & Shareholder-Friendly Cash Return:** Excluding $4,431.8M of ASC 842 operating lease liabilities (whose rent is expensed in EBIT), Net Corporate Debt stands at just $2,089.4M (1.15x LTM GAAP EBITDA), with zero bond maturities until August 2029 and $1.10B of undrawn revolver liquidity—supporting $450M–$750M in annual share buybacks alongside a 16-year consecutive dividend growth streak.",
    ]
    for tp in thesis_pillars:
        add_rich_paragraph(doc, tp, font_size=9.3, space_after=4.0, bullet=True)

    add_chart(
        doc, "chart_15_tam_market_share.png",
        "Figure 2 - Tractor Supply $225B U.S. Rural Lifestyle TAM, ~7.1% Share & 2030 Strategic Pillars",
        "TSCO Dec 2024 Investment Community Day, 2026 DEF 14A, Baird Conference (Jun 2025), internal estimates [ASSUMPTION].",
    )

    add_styled_heading(doc, "1.2 Balanced Risk Assessment & Disconfirming Evidence", level=2)
    add_rich_paragraph(
        doc,
        "Analytical objectivity requires weighing tangible near-term headwinds that explain the market's recent skepticism: (i) management withdrew its December 2024 long-term financial framework in Q2 FY2026 pending a Q4 FY2026 reset; (ii) TSCO must lap roughly **$100 million of FY2026 tariff-related benefits** in FY2027; (iii) Q3 FY2026 gross margin contracted 92 bps YoY on transportation inflation and price-value investments across ~50 essential SKUs; and (iv) rural counties skew older (~21% age 65+), potentially moderating big-ticket housing/equipment cycles. Full risk analysis across 12 distinct Company, Industry, Financial, and Macroeconomic risks follows from Task 1 below.",
    )

    # Render Section 9 Risk Assessment from Task 1 verbatim
    res_secs = parse_md_sections(RESEARCH_MD)
    render_md_lines(doc, res_secs.get("9. RISK ASSESSMENT", []), font_size=9.2)

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "2. COMPANY OVERVIEW & COMPETITIVE POSITIONING (COMPANY 101)", level=1)

    company101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", None),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Categories & Pet Healthcare Ecosystem",
         ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Disaggregated Net Sales by 5 Major Product Categories (FY2022A–FY2030E)", "TSCO FY24/FY25 10-K, Q3 FY26 10-Q, internal draft Revenue Model [ASSUMPTION].")),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", "2.5 Customers, Neighbor's Club & Go-to-Market",
         ("chart_06_neighbors_club_loyalty.png", "Figure 4 - Neighbor's Club Loyalty Scale & C.U.E. Repeat-Traffic Anchor", "TSCO Investor Day, News Releases, internal estimates [ASSUMPTION].")),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Rural Macro Dynamics",
         ("chart_04_store_footprint_tam_runway.png", "Figure 5 - U.S. Store Footprint Expansion vs. 3,200 Store TAM (100% U.S. Revenue)", "TSCO FY25 10-K, Q3 FY26 10-Q, internal draft Revenue Model [ASSUMPTION].")),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Economic Moat",
         ("chart_16_peer_operating_benchmark.png", "Figure 6 - Peer Operating Benchmark: LTM Gross Margin vs. EBITDA Margin", "Yahoo Finance (2026-11-27) & TSCO LTM Q3 FY26A GAAP Financials.")),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Long-Term Runway", None),
    ]
    for sec_key, heading_title, chart_spec in company101_map:
        add_styled_heading(doc, heading_title, level=2)
        render_md_lines(doc, res_secs.get(sec_key, []), font_size=9.2)
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_styled_heading(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 FY2026A)", level=2)
    add_rich_paragraph(
        doc,
        "Tractor Supply demonstrated remarkable top-line consistency through the post-pandemic retail normalization cycle, expanding consolidated net sales from **$14,204.7 million** in FY2022 (53-week fiscal year, +11.6% YoY) to **$14,555.7 million** in FY2023 (+2.5%), **$14,883.2 million** in FY2024 (+2.2%), **$15,524.0 million** in FY2025 (+4.3%), and **$15,942.1 million** in LTM Q3 FY2026A—extending its streak to 31 consecutive years of revenue growth. Gross margin expanded +142 bps cumulatively from **35.0% in FY2022** to **36.4% in FY2025** on lower inbound freight, Exclusive Brand penetration, and disciplined Everyday Low Price (EDLP) execution. However, muted comparable store sales (0.0% FY23, +0.2% FY24, +1.2% FY25, and -0.3% in 9M FY26) alongside multi-year supply chain, store remodeling, and digital investments pressured fixed-cost SG&A leverage, compressing GAAP operating margin from **10.16% in FY2023** to **9.45% in FY2025** and **8.19% in LTM Q3 FY2026A** (8.70% adjusted excluding $81.2M of Q2 FY2026 Petsense restructuring/impairment and VIP Petcare acquisition costs).",
    )
    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 7 - Consolidated Net Sales ($B) & YoY Revenue Growth Trajectory (FY2022A–FY2030E)",
        "TSCO FY24/FY25 10-K, Q3 FY26 10-Q, internal draft Financial Model [ASSUMPTION].",
    )
    add_chart(
        doc, "chart_05_comp_sales_decomposition.png",
        "Figure 8 - Comparable Store Sales Decomposition: Traffic vs. Average Ticket (FY2022A–FY2030E)",
        "TSCO FY24/FY25 10-K MD&A, Q3 FY26 10-Q & Earnings Call; FY26E–FY30E [ASSUMPTION].",
    )

    add_styled_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_rich_paragraph(
        doc,
        "Our five-year Base Case projections anchor FY2026E strictly within management's reaffirmed October 22, 2026 guidance and model a measured, achievable recovery through FY2030E (remaining below management's prior 10.5% upper-end operating margin target and 3%–5% comp stretch goal):",
    )
    proj_bullets = [
        "**Store Footprint & Revenue Growth (+5.5% FY25A–FY30E CAGR):** We model 110 net new Tractor Supply openings in FY2026E (91 opened in 9M 26) moderating to **90 net new stores/year in FY2027E–FY2030E** (reaching 2,865 Tractor Supply stores + 135 stabilized Petsense stores = 3,000 total stores by FY30E). Comparable store sales recover from **-0.2% in FY26E** to **+2.2% (FY27E)** and **+3.0%–3.2% (FY28E–FY30E)**, lifting net sales from $16,020.8M (FY26E) to **$20,263.9M by FY30E**.",
        "**Gross Margin (+60 bps Recovery to 36.9% by FY30E):** Following FY2026E's 36.3% trough (reflecting Q3 price-value investments and $5.9M Petsense inventory impairment), gross margin edges up to 36.4% (FY27E — conservatively absorbing the ~$100M FY26 tariff-benefit lap) before reaching **36.9% by FY30E** via Nampa DC freight savings, >$50M vendor cost renegotiations, Exclusive Brands mix, and high-margin Retail Media.",
        "**SG&A Operating Leverage & Margin Restoration:** Ex-D&A SG&A (inclusive of ~0.40% SBC) declines from **24.4% in FY26E** to **23.9% in FY27E** and **23.5% by FY30E** as >$75M of targeted SG&A reductions, non-recurrence of Q2 2026 VIP Petcare acquisition costs, and >2% comps restore fixed-cost leverage. GAAP Operating Margin rebounds from **8.21% (FY26E)** to **9.10% (FY27E)** and **10.10% (FY30E)**, while GAAP Diluted EPS compounds at **+9.5% CAGR** from $2.06 (FY25A) to **$3.24 (FY30E)**.",
        "**CapEx Moderation, Sale-Leaseback Recycling & Working Capital:** Gross CapEx steps down from $894.8M (5.8% of sales, FY25A) and $849.1M (5.3%, FY26E) to **4.1%–4.6% of sales in FY27E–FY30E** following Nampa DC completion. Sale-leaseback proceeds normalize from $256.1M (FY25A) to $153M–$170M/yr (~0.8%–1.0% of sales), keeping Net CapEx near 3.3%–3.6% of sales. Inventory turns improve gradually (115 DIO in FY26E -> 109 DIO by FY30E), driving Levered FCF (net of SLB) from $876.2M (FY26E) to **$1,573.0M by FY30E**.",
    ]
    for pb_t in proj_bullets:
        add_rich_paragraph(doc, pb_t, font_size=9.2, space_after=3.5, bullet=True)

    add_chart(
        doc, "chart_07_gross_and_ebit_margins.png",
        "Figure 9 - Gross Margin & GAAP Operating Margin Recovery Trajectory (FY2022A–FY2030E)",
        "TSCO Financial Model Income Statement Tab (Base Case FY26E–FY30E [ASSUMPTION]).",
    )
    add_chart(
        doc, "chart_08_ebitda_and_eps_growth.png",
        "Figure 10 - GAAP EBITDA ($B) & Post-Split Diluted EPS ($) Compounding (FY2022A–FY2030E)",
        "TSCO Financial Model Income Statement Tab (SBC expensed; post-5-for-1 split).",
    )

    add_styled_heading(doc, "3.3 Cash Flow, Balance Sheet, ASC 842 Leases & Capital Allocation", level=2)
    add_rich_paragraph(
        doc,
        "A core analytical feature of Tractor Supply's balance sheet is the explicit separation between **Corporate Financial Debt** (**$2,288.3M** as of September 26, 2026: $2,230.3M carrying LT debt across four senior notes tranches and $200M revolver draw, plus $58.0M finance leases) and **ASC 842 Operating Lease Liabilities** (**$4,431.8M**, matched by $4,220.1M ROU assets). Because Tractor Supply leases ~97% of its store base and expenses 100% of operating lease rent ($559.1M fixed + $115.9M variable in FY25) inside GAAP SG&A, corporate financial leverage remains highly conservative at **1.15x Net Corporate Debt / GAAP EBITDA** (de-levering to 0.81x in FY27E and 0.41x by FY30E). Following the May 2026 $1.30B credit facility extension (maturing 2031) and August 2026 $500M 5.20% Senior Notes issuance (due 2032), TSCO faces **zero senior note maturities until August 2029**.",
    )
    add_chart(
        doc, "chart_09_fcf_and_capex_intensity.png",
        "Figure 11 - Cash Flow Inflection: CFO, Gross vs. Net CapEx & Levered FCF Net of SLB",
        "TSCO Financial Model Cash Flow Statement Tab (FY26E–FY30E [ASSUMPTION]).",
    )
    add_chart(
        doc, "chart_10_working_capital_efficiency.png",
        "Figure 12 - Working Capital Discipline: Inventory Days (DIO) vs. Payable Days (DPO)",
        "TSCO Financial Model Balance Sheet Tab (FY22A–FY30E).",
    )
    add_chart(
        doc, "chart_11_debt_and_lease_structure.png",
        "Figure 13 - Corporate Financial Debt vs. ASC 842 Operating Lease Liabilities & Net Leverage",
        "TSCO Financial Model Balance Sheet Tab (Q3 FY26A & FY22A–FY30E).",
    )
    add_chart(
        doc, "chart_13_debt_maturity_schedule.png",
        "Figure 14 - Corporate Debt Maturity Profile ($2,250M Principal; Zero Maturities Until 2029)",
        "TSCO Q3 FY2026 Form 10-Q Note 5 (as of Sep 26, 2026).",
    )
    add_chart(
        doc, "chart_12_capital_allocation_waterfall.png",
        "Figure 15 - Multi-Year Capital Allocation Deployment (Net CapEx, M&A, Buybacks & Dividends)",
        "TSCO Cash Flow Statement Tab (FY22A–FY30E [ASSUMPTION]).",
    )

    add_styled_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_rich_paragraph(
        doc,
        "Using the single workbook-wide Case toggle (Scenarios!B4), we stress-tested TSCO's entire 3-statement and DCF architecture across Bear (Case=1, 25% weight), Base (Case=2, 55% weight), and Bull (Case=3, 20% weight) regimes—confirming exact 0.00 Balance Sheet and Cash Flow tie-out checks across every case and period.",
    )
    sc_hdr = ["Scenario (Case Switch)", "Prob.", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp ($/sh)", "Blended Value ($/sh)", "Implied Return"]
    sc_rows = [
        [s["name"], f"{s['prob']*100:.0f}%", f"{s['rev_cagr']*100:.1f}%", f"{s['ebitm_30']*100:.1f}%", f"${s['dcf_perp']:.2f}", f"${s['blended']:.2f}", f"{s['return']*100:+.1f}%"]
        for s in snap["scenarios"]
    ]
    add_data_table(
        doc, sc_hdr, sc_rows,
        col_widths=[2.15, 0.55, 0.95, 0.95, 0.85, 0.95, 0.80],
        bold_rows={1, 3}, highlight_rows={3}, font_size=8.0,
        caption="Table 1 - Bear / Base / Bull Scenario Outputs & Probability-Weighted Expected Value",
        source="TSCO Financial Model Scenarios & Valuation Summary Tabs (verified via LibreOffice).",
    )
    add_chart(
        doc, "chart_14_scenario_revenue_ebit.png",
        "Figure 16 - Bear / Base / Bull Scenario Operating Drivers & Implied Share Prices",
        "TSCO Financial Model Scenarios & Valuation Summary Tabs [ASSUMPTION].",
    )

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 + CHARTS 17-20)
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "4. MULTI-METHODOLOGY VALUATION ANALYSIS", level=1)

    val_secs = parse_md_sections(VALUATION_MD)
    add_styled_heading(doc, "4.1 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
    render_md_lines(doc, val_secs.get("3. DISCOUNTED CASH FLOW (DCF) ANALYSIS", []), font_size=9.1)

    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 17 - DCF 5×5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)",
        "TSCO Financial Model DCF Tab (live SUMPRODUCT 5×5 grid, EOY t=5.0 discounting; center = $44.08).",
        width_in=5.5,
    )
    add_chart(
        doc, "chart_29_dcf_value_bridge.png",
        "Figure 18 - Base Case DCF Enterprise-to-Equity Value Waterfall Bridge ($44.08/sh)",
        "TSCO Financial Model DCF Tab (WACC 8.00%, g 2.50%, 521.52M TSM diluted shares).",
    )

    add_styled_heading(doc, "4.2 Comparable Companies Analysis (Ex-ASC 842 Operating Leases)", level=2)
    render_md_lines(doc, val_secs.get("4. COMPARABLE COMPANY ANALYSIS (EX-ASC 842 OPERATING LEASES)", []), font_size=9.1)
    add_chart(
        doc, "chart_30_comps_peer_multiples.png",
        "Figure 19 - Comparable Companies Trading Multiples (LTM EV/EBITDA & Forward P/E)",
        "Yahoo Finance (2026-11-27 close) & TSCO Comparable Companies Tab (EV excludes ASC 842 operating leases).",
    )

    add_styled_heading(doc, "4.3 Valuation Football Field, Blended 12M Target & Catalysts", level=2)
    render_md_lines(doc, val_secs.get("5. MULTI-METHODOLOGY FOOTBALL FIELD & SCENARIO ANALYSIS", []), font_size=9.1)
    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 20 - Multi-Methodology Valuation Football Field (12-Month Target: $47.00 | BUY)",
        "TSCO Financial Model Valuation Summary Tab & Yahoo Finance (2026-11-27).",
    )
    render_md_lines(doc, val_secs.get("6. CATALYSTS & RISKS TO PRICE TARGET", []), font_size=9.1)

    # ==========================================================================
    # APPENDIX A: EXTENDED 10-PERIOD MODEL TABLES
    # ==========================================================================
    doc.add_page_break()
    add_styled_heading(doc, "APPENDIX A: CONSOLIDATED FINANCIAL MODEL SUMMARY TABLES", level=1)

    ann_i = [0, 1, 2, 3, 5, 6, 7, 8, 9]
    a_hdr = ["Income Statement ($M, ex-EPS)"] + [snap["periods"][i] for i in ann_i]
    a_rows = [
        ["Net Sales"] + [f"${is_d['rev'][i]:,.0f}" for i in ann_i],
        ["YoY Growth (%)"] + [f"{is_d['rev_g'][i]*100:+.1f}%" for i in ann_i],
        ["Gross Profit"] + [f"${is_d['gp'][i]:,.0f}" for i in ann_i],
        ["Gross Margin (%)"] + [f"{is_d['gm'][i]*100:.1f}%" for i in ann_i],
        ["SG&A (ex-D&A, incl. SBC)"] + [f"${is_d['sga'][i]:,.0f}" for i in ann_i],
        ["D&A"] + [f"${is_d['da'][i]:,.0f}" for i in ann_i],
        ["Impairment Expense"] + [f"${is_d['impair'][i]:,.0f}" for i in ann_i],
        ["Operating Income (GAAP EBIT)"] + [f"${is_d['ebit'][i]:,.0f}" for i in ann_i],
        ["Operating Margin (%)"] + [f"{is_d['ebitm'][i]*100:.1f}%" for i in ann_i],
        ["GAAP EBITDA (SBC Expensed)"] + [f"${is_d['ebitda'][i]:,.0f}" for i in ann_i],
        ["Interest Expense, Net"] + [f"${is_d['int_net'][i]:,.0f}" for i in ann_i],
        ["Income Tax Expense"] + [f"${is_d['tax'][i]:,.0f}" for i in ann_i],
        ["GAAP Net Income"] + [f"${is_d['ni'][i]:,.0f}" for i in ann_i],
        ["Diluted Shares (M)"] + [f"{is_d['dil_sh'][i]:.1f}" for i in ann_i],
        ["GAAP Diluted EPS ($)"] + [f"${is_d['eps'][i]:.2f}" for i in ann_i],
        ["Dividends Per Share ($)"] + [f"${is_d['dps'][i]:.2f}" for i in ann_i],
    ]
    add_data_table(
        doc, a_hdr, a_rows,
        col_widths=[1.80] + [0.60] * 9,
        bold_rows={0, 2, 7, 9, 12, 14}, highlight_rows={7, 14}, font_size=6.8,
        caption="Table A1 - Consolidated Income Statement (FY2022A–FY2030E Base Case)",
        source="TSCO_Financial_Model_2026-11-30.xlsx (Income Statement Tab); FY26E–FY30E [ASSUMPTION].",
    )

    cf_hdr = ["Cash Flow & Balance Sheet ($M)"] + [snap["periods"][i] for i in ann_i]
    cf_rows = [
        ["Cash from Operations (CFO)"] + [f"${cf_d['cfo'][i]:,.0f}" for i in ann_i],
        ["Gross Capital Expenditures"] + [f"(${abs(cf_d['capex'][i]):,.0f})" for i in ann_i],
        ["Sale-Leaseback Proceeds"] + [f"${cf_d['slb_proc'][i]:,.0f}" for i in ann_i],
        ["Levered FCF (Standard)"] + [f"${cf_d['fcf_std'][i]:,.0f}" for i in ann_i],
        ["Levered FCF (Net of SLB)"] + [f"${cf_d['fcf_net_slb'][i]:,.0f}" for i in ann_i],
        ["Share Repurchases"] + [f"(${abs(cf_d['buybacks'][i]):,.0f})" for i in ann_i],
        ["Cash Dividends Paid"] + [f"(${abs(cf_d['dividends'][i]):,.0f})" for i in ann_i],
        ["Ending Cash & Equivalents"] + [f"${bs_d['cash'][i]:,.0f}" for i in ann_i],
        ["Inventories"] + [f"${bs_d['inv'][i]:,.0f}" for i in ann_i],
        ["Total Assets"] + [f"${bs_d['total_assets'][i]:,.0f}" for i in ann_i],
        ["Corporate Financial Debt"] + [f"${bs_d['corp_debt'][i]:,.0f}" for i in ann_i],
        ["ASC 842 Operating Leases"] + [f"${bs_d['op_leases'][i]:,.0f}" for i in ann_i],
        ["Total Stockholders' Equity"] + [f"${bs_d['equity'][i]:,.0f}" for i in ann_i],
        ["Net Corp. Debt / EBITDA"] + [f"{bs_d['net_debt_ebitda'][i]:.2f}x" for i in ann_i],
    ]
    add_data_table(
        doc, cf_hdr, cf_rows,
        col_widths=[1.80] + [0.60] * 9,
        bold_rows={0, 4, 9, 10, 12, 13}, highlight_rows={4, 13}, font_size=6.8,
        caption="Table A2 - Cash Flow Statement & Balance Sheet Highlights (FY2022A–FY2030E Base Case)",
        source="TSCO_Financial_Model_2026-11-30.xlsx (Cash Flow & Balance Sheet Tabs); Balance Check = 0.00 all periods.",
    )

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    add_styled_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    refs = [
        ("SEC EDGAR — TSCO FY2025 Form 10-K (filed Feb 19, 2026): ", "https://www.sec.gov/Archives/edgar/data/916365/000091636526000014/tsco-20251227.htm"),
        ("SEC EDGAR — TSCO FY2024 Form 10-K (filed Feb 20, 2025): ", "https://www.sec.gov/Archives/edgar/data/916365/000091636525000076/tsco-20241228.htm"),
        ("SEC EDGAR — TSCO Q3 FY2026 Form 10-Q (ended Sep 26, 2026; filed Nov 5, 2026): ", "https://www.sec.gov/Archives/edgar/data/916365/000091636526000079/tsco-20260926.htm"),
        ("SEC EDGAR — TSCO 2026 Definitive Proxy Statement DEF 14A (filed Mar 26, 2026): ", "https://www.sec.gov/Archives/edgar/data/916365/000119312526126620/d16327ddef14a.htm"),
        ("SEC EDGAR — TSCO Q3 FY2026 Earnings Release Form 8-K Ex. 99.1 (filed Oct 22, 2026): ", "https://www.sec.gov/Archives/edgar/data/916365/000091636526000069/ex991-q32026earningsrelease.htm"),
        ("Tractor Supply Investor Relations — Life Out Here 2030 Community Day (Dec 5, 2024): ", "https://corporate.tractorsupply.com/newsroom/news-releases/news-releases-details/2024/Tractor-Supply-Unveils-Life-Out-Here-2030-Strategy-at-2024-Investment-Community-Day/default.aspx"),
        ("Tractor Supply Q3 FY2026 Earnings Call Transcript Summary (Oct 22, 2026): ", "https://www.fool.com/earnings/call-transcripts/2026/10/22/tractor-supply-tsco-q3-2026-earnings-call-transcript/"),
        ("Tractor Supply Investor Relations Portal: ", "https://ir.tractorsupply.com/"),
    ]
    for label, url in refs:
        pr = doc.add_paragraph()
        pr.paragraph_format.space_before = Pt(0)
        pr.paragraph_format.space_after = Pt(2.5)
        pr.paragraph_format.left_indent = Inches(0.20)
        pr.paragraph_format.first_line_indent = Inches(-0.12)
        r0 = pr.add_run("■ " + label)
        r0.font.name = "Calibri"
        r0.font.size = Pt(8.5)
        r0.font.color.rgb = DARK_RGB
        add_hyperlink(pr, url, url)
    add_rich_paragraph(
        doc,
        "Market Data & Peer Benchmarks: Yahoo Finance (yfinance) daily unadjusted closing prices, 52-week ranges, 10-Year US Treasury Yield (^TNX = 4.936%), and peer financial statements/multiples for TSCO, HD, LOW, ORLY, AZO, WMT, COST, DG, and CHWY as of November 27, 2026 close.",
        font_size=8.5, space_after=6.0, bullet=True,
    )

    # ==========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_styled_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or relied upon for trading or portfolio execution prior to formal supervisory approval.",
        "**Not Investment Advice:** This draft report is prepared solely for internal analytical review and informational purposes. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy.",
        "**Data Sources, Assumptions & Accounting Methodology:** All historical financial figures are sourced directly from Tractor Supply Company's audited Form 10-K filings, unaudited Form 10-Q filings, Form 8-K earnings releases, and DEF 14A proxy statements filed with the U.S. Securities and Exchange Commission (CIK 0000916365), adjusted for the December 19, 2024 5-for-1 stock split. Forward financial projections, scenario parameters, WACC inputs, and relative multiples represent illustrative analyst assumptions ([ASSUMPTION]) subject to independent human verification. GAAP and Non-GAAP metrics are explicitly separated and reconciled; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF UFCF; ASC 842 operating lease liabilities ($4,431.8M) are explicitly separated from corporate financial debt ($2,288.3M) to prevent double-counting operating lease rent.",
        "**Standardized Rating System:** Buy (>= +15.0% 12-month expected price return); Hold (-10.0% to +15.0% 12-month expected price return); Sell (<= -10.0% 12-month expected price return).",
        "**Review Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30.",
    ]
    for dtxt in disclosures:
        add_rich_paragraph(doc, dtxt, font_size=8.4, space_after=4.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:,.1f} KB)")


if __name__ == "__main__":
    build_report()
