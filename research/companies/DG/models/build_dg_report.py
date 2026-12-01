#!/usr/bin/env python3
"""
Dollar General Corporation (NYSE: DG) — Institutional Initiating Coverage DOCX Assembler (Task 5)
Programmatically assembles research/companies/DG/reports/DG_Initiation_Report_2026-11-30.docx
from verified Task 1 prose, Task 2/3 recalculated Excel tables (data_only=True), and Task 4 300 DPI PNGs.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DG_DIR = REPO_ROOT / "research/companies/DG"
MODEL_PATH = DG_DIR / "models/DG_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = DG_DIR / "reports/DG_Research_Document_2026-11-30.md"
TASK3_PATH = DG_DIR / "reports/DG_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = DG_DIR / "reports/charts"
OUT_DOCX = DG_DIR / "reports/DG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
LGREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x2E, 0x7D, 0x32)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=80, right=80):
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


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "17")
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


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* and `code` inline markdown cleanly — zero raw tokens left!"""
    # Strip backticks cleanly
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
        r.font.color.rgb = base_color


def add_heading_bar(doc, text: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text.upper())
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.color.rgb = NAVY_RGB
    else:
        r = p.add_run(text)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.color.rgb = NAVY_RGB
    return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=size)
    return p


def add_bullet_p(doc, text: str, marker: str = "•", size: float = 9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(f"{marker} ")
    mr.bold = True
    mr.font.name = "Calibri"
    mr.font.size = Pt(size)
    mr.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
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
    p_img.paragraph_format.space_before = Pt(1)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.italic = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     bold_rows: set[int] | None = None, highlight_rows: set[int] | None = None,
                     font_size: float = 8.2, col_widths: list[float] | None = None,
                     caption: str | None = None, source: str | None = None):
    if caption:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(caption)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        c = hdr_row.cells[j]
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=45, bottom=45, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_bld = is_hl or (i in bold_rows)
        fill = MBLUE_HEX if is_hl else (LGREY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            c = row_obj.cells[j]
            if fill:
                set_cell_shading(c, fill)
            set_cell_margins(c, top=26, bottom=26, left=50, right=50)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_bld
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(f"Source: {source}")
        r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(7.6); r.font.color.rgb = GREY_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Parse ## Section headers from Task 1 Research Document into clean blocks."""
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_block(doc, lines: list[str]):
    """Render markdown paragraphs, ### subheadings, bullets, and tables cleanly into python-docx (zero raw tokens)."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        # Detect markdown table
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|[\s:\-|]+\|\s*$", lines[i + 1]):
            hdrs = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells):
                    brows.add(len(trows))
                trows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells])
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=brows, font_size=8.0)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_p(doc, txt, marker="•", size=9.2)
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and ln.count("*") == 2:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln[1:-1])
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.2); r.font.color.rgb = GREY_RGB
            i += 1
            continue
        add_body_p(doc, ln, space_after=4.5, size=9.4)
        i += 1


def fmt_m(v): return f"{v:,.1f}" if isinstance(v, (int, float)) else str(v)
def fmt_p(v): return f"{v*100:.1f}%" if isinstance(v, (int, float)) else str(v)
def fmt_p2(v): return f"{v*100:.2f}%" if isinstance(v, (int, float)) else str(v)
def fmt_d(v): return f"${v:,.2f}" if isinstance(v, (int, float)) else str(v)
def fmt_x(v): return f"{v:.1f}x" if isinstance(v, (int, float)) else str(v)


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_rev = wb["Revenue Model"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    task1_secs = parse_md_sections(TASK1_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Page setup: Letter, 0.70" left/right margins (7.10" usable width; charts capped at <=6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DOLLAR GENERAL CORPORATION (NYSE: DG)  |  INITIATING COVERAGE (BUY, PT $166.00)  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = GREY_RGB

        # Running footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First page footer
        ffp = sec.first_page_footer.paragraphs[0]
        ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | November 30, 2026")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(7.4); ffr.font.color.rgb = RED_RGB; ffr.bold = True

    # Set default Normal style font
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Banner
    bn_tbl = doc.add_table(rows=2, cols=1)
    bn_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bn_tbl)
    c0 = bn_tbl.cell(0, 0)
    set_cell_shading(c0, "C00000")
    set_cell_margins(c0, top=20, bottom=20, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.2); r0.font.color.rgb = WHITE_RGB

    c1 = bn_tbl.cell(1, 0)
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=42, bottom=42, left=85, right=85)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   DOLLAR GENERAL CORPORATION (NYSE: DG)")
    r1a.bold = True; r1a.font.name = "Calibri"; r1a.font.size = Pt(13.0); r1a.font.color.rgb = WHITE_RGB
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(1); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Consumer Staples / Discount & Rural Retail   |   Date: November 30, 2026   |   Market Anchor: $137.97 Close (2026-11-30)")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.5); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top 2-Column Tearsheet Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(2); p_sp.paragraph_format.space_after = Pt(2)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    remove_table_borders(top_tbl)
    left_c, right_c = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    left_c.width = Inches(2.75)
    right_c.width = Inches(4.35)
    set_cell_shading(left_c, LGREY_HEX)
    set_cell_margins(left_c, top=38, bottom=38, left=60, right=60)
    set_cell_margins(right_c, top=15, bottom=15, left=55, right=15)

    # Populate Rating Box on Left
    rating_lines = [
        ("Rating:", "BUY", GREEN_RGB, True, 11.0),
        ("Price (2026-11-30):", "$137.97", DARK_RGB, True, 9.0),
        ("12M Price Target:", "$166.00 (+20.3%)", NAVY_RGB, True, 9.5),
        ("Div Yield / Total Ret.:", "1.7% / +22.0%", DARK_RGB, False, 8.3),
        ("52-Week Range:", "$99.57 – $158.23", DARK_RGB, False, 8.3),
        ("Diluted Market Cap:", "$30.70B (222.5M sh)", DARK_RGB, False, 8.3),
        ("Funded EV (ex-Leases):", "$33.68B (9.6x LTM)", DARK_RGB, False, 8.3),
        ("Net Funded Debt:", "$2.98B (2.84x EBITDAR)", DARK_RGB, False, 8.3),
        ("Bear / Base / Bull:", "$116 / $166 / $200", DARK_RGB, False, 8.3),
        ("WACC / Terminal g:", "8.45% / 2.50%", DARK_RGB, False, 8.3),
    ]
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(1.2)
    for idx_r, (k, v, col_r, bld, sz) in enumerate(rating_lines):
        if idx_r > 0:
            lp = left_c.add_paragraph()
            lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(1.2)
        rk = lp.add_run(f"{k} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.color.rgb = GREY_RGB
        rv = lp.add_run(v)
        rv.bold = bld; rv.font.name = "Calibri"; rv.font.size = Pt(sz); rv.font.color.rgb = col_r

    # Analyst Review Block inside Left Box
    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(4); ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.bold = True; ar1.font.name = "Calibri"; ar1.font.size = Pt(8.0); ar1.font.color.rgb = NAVY_RGB
    ar2 = ap.add_run("Reviewer: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: INTERNAL DRAFT")
    ar2.font.name = "Calibri"; ar2.font.size = Pt(7.5); ar2.font.color.rgb = GREY_RGB

    # Right: Figure 1 Chart (cleanly sized to 3.70in inside 4.35in cell — ZERO clipping!)
    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(1)
    rr = rp.add_run("Figure 1 - Dollar General (DG) 24M Price & Relative Performance")
    rr.bold = True; rr.font.name = "Calibri"; rr.font.size = Pt(8.3); rr.font.color.rgb = NAVY_RGB
    rp2 = right_c.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(1)
    rp2.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.70))
    rp3 = right_c.add_paragraph()
    rp3.paragraph_format.space_before = Pt(0); rp3.paragraph_format.space_after = Pt(0)
    rr3 = rp3.add_run("Source: Yahoo Finance (yfinance) daily closes through 2026-11-30.")
    rr3.italic = True; rr3.font.name = "Calibri"; rr3.font.size = Pt(7.0); rr3.font.color.rgb = GREY_RGB

    # Main Section Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(3)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LBLUE_HEX}"/>'))
    r_bar = p_bar.add_run("  INITIATING COVERAGE — BUY ($166 PT)  |  BACK-TO-BASICS MARGIN REBUILD & BUYBACK RE-IGNITION")
    r_bar.bold = True; r_bar.font.name = "Calibri"; r_bar.font.size = Pt(9.4); r_bar.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1 (tight spacing so full Page 1 fits on single page!)
    p1_bullets = [
        "**Initiating at Buy with a $166.00 12M Price Target (+20.3% upside; +22.0% total return).** We initiate coverage on Dollar General (NYSE: DG), the #1 U.S. rural small-box discount retailer (21,148 stores; ~80% in towns of <=20,000 residents), as CEO Todd Vasos's 'Back to Basics' turnaround converts into sustained margin expansion and resumed capital returns. At $137.97 (9.3x FY26E Funded EV/EBITDA; 14.9x FY27E P/E), shares trade at a deep -3.5x EV/EBITDA discount to our 11-peer retail median (13.1x) despite 1H FY26 operating profit surging +20.2% YoY.",
        "**Shrink Collapse (-80 bps FY25A) & Remodel Engine Anchor 6.0%–6.85% EBIT Margin Rebuild.** Removing self-checkout across ~12,000 stores and rationalizing SKUs slashed disclosed shrink by -$294.6M in FY25 (2.29% -> 1.48% of sales; 1.37% in 1H FY26), lifting FY25 gross margin +107 bps to 30.66% and 1H FY26 +97 bps to 32.12%. Combined with ~4,250 annual Project Renovate (~6% comp lift) and Project Elevate (~3% lift) remodels, ~18,000-store same-day delivery, and high-margin DG Media Network (~$170M FY25 volume), we model GAAP EBIT margin rebuilding from 4.22% (FY24A trough) to 5.63% FY26E ($7.97 EPS, inside raised $7.80–$8.00 guidance) and 6.85% by FY30E (14.6% 5Y Diluted EPS CAGR) [ASSUMPTION].",
        "**Deleveraging Below 3.0x EBITDAR Unlocks Resumed Buybacks Alongside 1.7% Dividend.** Retiring $1.68B of funded debt in FY25 reduced gross funded debt to $4.57B (zero senior note maturities until May 2028) and brought Lease-Adjusted Debt / LTM EBITDAR down from 3.82x (FY24A) to 2.84x (Q2 FY26A) — clearing management's ~3.0x IG target (S&P BBB / Moody's Baa3, Stable) and unlocking up to $700M in 2H FY26 buybacks ($5.4B modeled 5Y buybacks).",
        "**Valuation Converges Tightly at $166/sh; Monitoring FTC Shelf-Pricing Overhang.** Perpetuity DCF (8.45% WACC, 2.50% g, implying a conservative 9.1x FY30E EBITDA = $166.85), 11.0x FY26E Funded EV/EBITDA ($165.96), and 18.0x FY27E P/E ($166.25) converge on our $166.00 target. Key risks include the Oct 26 / Nov 20, 2026 FTC + 30-state shelf-pricing lawsuit (Family Dollar settled for $63M on Nov 13), Walmart grocery/delivery share gains, SNAP sensitivity, and retail wage inflation.",
    ]
    for b in p1_bullets:
        p_b = add_bullet_p(doc, b, marker="■", size=8.0)
        p_b.paragraph_format.space_before = Pt(0.8)
        p_b.paragraph_format.space_after = Pt(2.2)
        p_b.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Financial & Valuation Summary Table (9 crisp rows fitting strictly on Page 1!)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Summary Metrics ($M, except EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    cur_ev = ws_dcf["C15"].value
    spot = ws_dcf["C7"].value
    p1_rows = [
        ["Net Sales ($M) / Same-Store Sales (%)"] + [f"{fmt_m(ws_is.cell(7, c).value)} ({fmt_p(ws_rev.cell(13, c).value)})" for c in p1_cols],
        ["Gross Profit Margin (%)"] + [fmt_p2(ws_is.cell(13, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP Operating Margin (%)"] + [fmt_p2(ws_is.cell(17, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in p1_cols],
        ["Diluted EPS (GAAP, $)"] + [fmt_d(ws_is.cell(29, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(24, c).value) for c in p1_cols],
        ["Lease-Adj. Debt / EBITDAR (x)"] + [f"{ws_bs.cell(48, c).value:.2f}x" for c in p1_cols],
        ["P/E (x) / Funded EV/EBITDA (x)"] + [f"{spot/ws_is.cell(29, c).value:.1f}x / {cur_ev/ws_is.cell(35, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows, bold_rows={0, 2, 5}, highlight_rows={3, 8}, font_size=7.4,
        source="DG FY23–FY25 Form 10-Ks, Q2 FY26 Form 10-Q, internal draft model [ASSUMPTION] (Funded EV $33.68B excludes $11.2B ASC 842 leases)."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    toc_guide = [
        ("1. Executive Investment Thesis & Key Risks", "5 Thesis Pillars, KPI Monitoring Scorecard & 12 Categorized Investment Risks"),
        ("2. Company 101: Business Model, History & Governance", "Overview, 87-Year History, Management Bios (Vasos, Lau, Taylor), Ownership & Formats"),
        ("3. Industry Overview, Competitive Landscape & TAM", "Rural Moat, Porter's Five Forces, 11-Peer Benchmarking & Store Whitespace"),
        ("4. Financial Analysis, Projections & Scenario Modeling", "FY22A–FY30E P&L, 4-Category Revenue Model, Cash Flow, Balance Sheet & Bear/Base/Bull"),
        ("5. Valuation Analysis & Price Target Reconciliation", "Gross-Cap WACC, 5Y DCF, 5×5 Sensitivities, 11-Peer Funded EV Comps & Football Field"),
        ("Appendix A: Extended Financial Model Schedules", "Full 10-Period Historical & Projected Balance Sheet and Cash Flow Statements"),
        ("Appendix B: Data Sources & Primary References", "Dated SEC EDGAR Filings, FTC Litigation Filings, Earnings Releases & Market Data"),
        ("Appendix C: Disclosures & Important Disclaimers", "Draft Notice, Assumption Tagging & Analyst Review Sign-Off Block"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope & Key Exhibits"], [[a, b] for a, b in toc_guide], font_size=8.6)
    add_body_p(doc, "Note: All historical figures are reconciled directly to Dollar General's audited FY2023–FY2025 Form 10-Ks and unaudited Q2 FY2026 Form 10-Q (SEC CIK 0000029534). All forward projections (FY2026E–FY2030E) represent illustrative internal draft assumptions [ASSUMPTION] synchronized with DG_Financial_Model_2026-11-30.xlsx.", size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_heading_bar(doc, "1.1 Five Pillars of Our Buy Thesis ($166.00 Target Price)", level=2)

    thesis_pillars = [
        "**Pillar 1 — Proven Shrink Collapse & Gross Margin Recovery (+107 bps FY25A; +97 bps 1H FY26A).** Unlike unproven retail turnarounds, Dollar General's gross margin inflection is already visible in audited filings. Under CEO Todd Vasos's 'Back to Basics' plan, removing or converting self-checkout lanes across ~12,000 stores, rationalizing >1,000 SKUs, and cutting per-store inventory (-2.7% YoY in Q2 FY26) reduced disclosed inventory shrink from $928.9M (2.29% of sales) in FY24A to $634.3M (1.48%) in FY25A — a -$294.6M (-80 bps) single-year tailwind — with shrink improving another -15 bps YoY in 1H FY26 to 1.37%. Combined with 6 consecutive quarters of positive comps across all 4 merchandising categories and scaling high-margin DG Media Network volume (~$170M FY25A -> ~$480M FY30E [ASSUMPTION]), we forecast gross margin expanding +159 bps from 30.66% (FY25A) to 32.25% by FY30E.",
        "**Pillar 2 — Credible Rebuild to Management's 6.0%–7.0% Operating Margin Target.** GAAP operating margin troughed at 4.22% in FY24A (depressed by $214.2M in Q4 store portfolio/pOpshelf impairments and peak shrink), rebounded +94 bps to 5.16% in FY25A, and reached 6.38% in 1H FY26A (including +66 bps Q2 tariff refund). Our Base Case models disciplined GAAP EBIT margin progression to 5.63% in FY26E ($7.97 EPS, within raised $7.80–$8.00 guidance), crossing 6.00% in FY27E, 6.40% in FY28E, and 6.85% by FY30E — still 194–256 bps below FY21–FY22's 8.8%–9.4% peak, yet generating a 14.6% 5-year Diluted EPS CAGR ($6.85 -> $13.51) [ASSUMPTION].",
        "**Pillar 3 — High-ROI Remodel Engine & Rural Omnichannel Extension.** Management deliberately slowed new unit growth from 987 stores (FY23A) to ~460 planned openings in FY26E while redirecting $1.4B–$1.5B of annual CapEx into ~4,250 remodels per year (~2,000 Project Renovate targeting ~6% Year-1 comp lift; ~2,250 Project Elevate targeting ~3% lift). Upgrading ~20% of the fleet annually, reinforced by same-day delivery across ~18,000 stores (myDG Delivery, DoorDash, Uber Eats — delivering ~80% sales incrementality), underpins durable 2.3%–2.8% Base Case comps without straining store labor or balance sheet leverage.",
        "**Pillar 4 — Investment-Grade Deleveraging Complete; Buyback Engine Re-Ignited.** By applying FY25's $3.63B CFO to retire $1.68B of debt (leaving zero senior note maturities until May 2028), Dollar General lowered gross funded debt to $4,570.8M and reduced Lease-Adjusted Debt / LTM EBITDAR from 3.82x (FY24A) to 2.84x (Q2 FY26A) — below management's ~3.0x investment-grade target (S&P BBB / Moody's Baa3, Stable). Management consequently resumed share repurchases (up to $700M in 2H FY26E). We project $5.4B in cumulative 5-year buybacks alongside $2.7B in cash dividends while deleveraging further to 2.21x EBITDAR by FY30E [ASSUMPTION].",
        "**Pillar 5 — Compelling Valuation Margin of Safety Across Three Independent Methods.** At 9.3x FY26E Funded EV/EBITDA (9.6x LTM) and 14.9x FY27E P/E, DG trades at a -3.5x EV/EBITDA discount to our 11-peer retail median (13.1x) and -2.4x below direct peer Dollar Tree (12.0x). Our Perpetuity DCF (8.45% WACC, 2.50% g, implying just 9.1x FY30E EBITDA = $166.85), 11.0x FY26E Funded EV/EBITDA ($165.96), and 18.0x FY27E P/E ($166.25) converge tightly on our $166.00 target (+20.3% upside; +22.0% total return).",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, marker="■", size=9.2)

    # KPI Monitoring Scorecard Table
    kpi_hdr = ["KPI / Turnaround Milestone", "FY2024A", "FY2025A", "1H FY26A", "FY2026E Base", "FY2030E Base", "Red Flag Threshold"]
    kpi_rows = [
        ["Same-Store Sales Growth (%)", "+1.4%", "+3.0%", "+2.75%", "+2.7%", "+2.3%", "< +1.0% / Neg. Traffic"],
        ["Inventory Shrink (% of Sales)", "2.29%", "1.48%", "1.37%", "1.32%", "1.08%", "Rebounds > 1.55%"],
        ["Gross Profit Margin (%)", "29.59%", "30.66%", "32.12%", "31.45%", "32.25%", "Falls < 30.5%"],
        ["GAAP Operating Margin (%)", "4.22%", "5.16%", "6.38%", "5.63%", "6.85%", "Stalls < 5.2%"],
        ["Diluted EPS (GAAP, $)", "$5.11", "$6.85", "$4.49", "$7.97", "$13.51", "Misses < $7.60 FY26E"],
        ["Lease-Adj. Debt / EBITDAR", "3.82x", "3.00x", "2.84x*", "2.79x", "2.21x", "Rises > 3.25x / IG Cut"],
    ]
    add_styled_table(doc, kpi_hdr, kpi_rows, bold_rows={3, 4}, highlight_rows={5}, font_size=8.0,
                     caption="Table 1 - Dollar General Turnaround KPI Monitoring Scorecard (*LTM Q2 FY26A)",
                     source="DG FY25 Form 10-K, Q2 FY26 Form 10-Q, internal draft model [ASSUMPTION].")

    add_heading_bar(doc, "1.2 Balanced Risk Assessment & Disconfirming Evidence", level=2)
    render_md_block(doc, task1_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Sections 1–5 + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. Company 101: Business Model, History, Management & Formats", level=1)

    add_heading_bar(doc, "2.1 Company Overview", level=2)
    render_md_block(doc, task1_secs.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_04_store_footprint_top_states.png",
              "Figure 4 - Geographic Store Concentration: Top 15 U.S. States (69% of 20,959 Stores as of Feb 27, 2026)",
              "DG FY2025 Form 10-K (Item 2, Properties; plus 17 stores in Mexico; 21,148 total stores by July 31, 2026).")

    add_heading_bar(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_md_block(doc, task1_secs.get("2. COMPANY HISTORY & STRATEGIC EVOLUTION", []))

    add_heading_bar(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, task1_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_heading_bar(doc, "2.4 Products, Merchandising & Store Formats", level=2)
    render_md_block(doc, task1_secs.get("4. PRODUCTS, MERCHANDISING & STORE FORMATS", []))
    add_chart(doc, "chart_05_store_count_and_remodels.png",
              "Figure 5 - Real Estate Pivot: Moderated New Store Growth vs. ~4,250 Annual Remodel Wave",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 Earnings Release, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_16_dg_media_and_delivery.png",
              "Figure 16 - High-Margin Digital Ecosystem: DG Media Network & myDG Same-Day Delivery",
              "DG Q4 FY25 & Q2 FY26 Earnings Calls (FY25 ~$170M DGMN, ~18K delivery stores); projections [ASSUMPTION].")

    add_heading_bar(doc, "2.5 Customers, Rural Moat & Go-to-Market", level=2)
    render_md_block(doc, task1_secs.get("5. CUSTOMERS, RURAL MOAT & GO-TO-MARKET", []))

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM (Task 1 Secs 6–8)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. Industry Overview, Competitive Landscape & Market Opportunity", level=1)

    add_heading_bar(doc, "3.1 Industry Overview & Porter's Five Forces", level=2)
    render_md_block(doc, task1_secs.get("6. INDUSTRY OVERVIEW", []))

    add_heading_bar(doc, "3.2 Competitive Landscape & Peer Positioning", level=2)
    render_md_block(doc, task1_secs.get("7. COMPETITIVE LANDSCAPE", []))
    add_chart(doc, "chart_18_competitive_positioning_matrix.png",
              "Figure 18 - Competitive Valuation Map: LTM EBITDA Margin vs. Funded EV/EBITDA (11 Peers + DG)",
              "Yahoo Finance (yfinance) & SEC/SEDAR filings as of 2026-11-30 (Funded EV excludes ASC 842 / IFRS 16 leases).")

    add_heading_bar(doc, "3.3 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_block(doc, task1_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", []))

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_heading_bar(doc, "4.1 Historical Performance & Recent Inflection (FY2022A – LTM Q2 FY2026A)", level=2)
    add_body_p(doc, "Dollar General's five-year financial arc illustrates both the structural resilience of rural small-box top-line demand and the dramatic earnings leverage embedded in store-level execution. Across FY2022A–FY2025A, consolidated net sales compounded steadily from $37,844.9M (53-week year including $678.1M 53rd-week revenue) to $42,724.4M (+5.2% YoY in FY2025A), reaching $43,638.0M on an LTM Q2 FY2026 basis. Yet GAAP operating profit compressed nearly 50% from $3,328.3M (8.79% margin) in FY2022A to a trough of $1,714.1M (4.22%) in FY2024A as inventory shrink climbed to $928.9M (2.29% of sales), consumables mix climbed to 82.17%, retail wage inflation elevated SG&A to 25.37%, and Q4 FY2024 absorbed $214.2M in store portfolio/pOpshelf impairment charges plus $17.9M in COGS liquidation markdowns (FY2025 Form 10-K, Note 12).")
    add_body_p(doc, "FY2025A and 1H FY2026A mark a decisive operational inflection. In FY2025A, gross profit surged +9.0% YoY to $13,099.7M (+107 bps to 30.66%) primarily on an -80 bps (-$294.6M) reduction in inventory shrink to $634.3M, driving +28.6% GAAP EBIT growth ($2,203.7M; 5.16% margin), +34.1% Diluted EPS growth ($6.85), and +21.3% CFO growth ($3,634.5M). First-half FY2026 results accelerated further: Q2 FY2026 same-store sales climbed +3.5% (+2.0% traffic, +1.5% ticket), 1H gross margin expanded +97 bps to 32.12% (including +81 bps net Q2 tariff refund benefit), 1H GAAP operating profit grew +20.2% to $1,407.7M (6.38% margin), and Diluted EPS jumped +23.4% to $4.49 — prompting management to raise full-year FY2026 guidance to 4.0%–4.3% net sales growth, 2.5%–2.9% comps, and $7.80–$8.00 Diluted EPS (Q2 FY2026 Form 10-Q & Release, August 27, 2026).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Net Sales ($B) & YoY Growth Trajectory (FY22A–FY30E)",
              "DG FY23–FY25 Form 10-Ks, internal Base Case draft estimates [ASSUMPTION] (FY26E–FY30E).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Net Sales by 4 Disclosed Merchandising Categories (FY22A–FY30E Stacked Area)",
              "DG FY23–FY25 Form 10-Ks (Note 10), internal Base Case model [ASSUMPTION].")

    # Table 2: Revenue Model by Merchandising Category (FY23A-FY30E)
    fin_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY23A, FY24A, FY25A, LTM, FY26E..FY30E
    fin_hdrs = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM 2Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Consumables ($M)"] + [fmt_m(ws_rev.cell(17, c).value) for c in fin_cols],
        ["Seasonal ($M)"] + [fmt_m(ws_rev.cell(18, c).value) for c in fin_cols],
        ["Home Products ($M)"] + [fmt_m(ws_rev.cell(19, c).value) for c in fin_cols],
        ["Apparel ($M)"] + [fmt_m(ws_rev.cell(20, c).value) for c in fin_cols],
        ["Total Net Sales ($M)"] + [fmt_m(ws_rev.cell(21, c).value) for c in fin_cols],
        ["YoY Net Sales Growth (%)"] + [fmt_p(ws_rev.cell(22, c).value) for c in fin_cols],
        ["Same-Store Sales (Comp %)"] + [fmt_p(ws_rev.cell(13, c).value) for c in fin_cols],
        ["Ending Store Count (#)"] + [f"{int(ws_rev.cell(9, c).value):,}" for c in fin_cols],
        ["Avg. Sales per Store ($M)"] + [f"${ws_rev.cell(14, c).value:.2f}" for c in fin_cols],
        ["Project Renovate + Elevate (#)"] + [f"{int(ws_rev.cell(11, c).value + ws_rev.cell(12, c).value):,}" for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, rev_rows, bold_rows={4, 6}, highlight_rows={4}, font_size=7.4,
                     caption="Table 2 - Revenue Model & Store Unit Economics (4 Disclosed Merchandising Categories, Reconciled 0.00)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Revenue Model tab; FY23A–LTM actuals, FY26E–FY30E [ASSUMPTION]).")

    add_heading_bar(doc, "4.2 Detailed Forecast Assumptions & Margin Rebuild Bridge (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(doc, "Our five-year Base Case forecast (FY2026E–FY2030E) is anchored directly to management's raised FY2026 guidance and 2028–2029 Long-Term Financial Framework (6.0%–7.0% operating margin, 2%–3% comps, 10%+ EPS growth), while retaining conservative cushions for hourly wage inflation, elevated remodel depreciation, WOTC tax expiration, and ongoing FTC compliance costs:")
    proj_bullets = [
        "**Top-Line & Store Unit Economics (~4.1% 5Y Revenue CAGR to $52.1B):** We model net store additions moderating to +380 in FY26E (~460 openings less ~80 closures) and +420–450/yr in FY27E–FY30E (~2.0% unit growth to 23,033 ending stores), paired with 2.7% FY26E comps (exact midpoint of 2.5%–2.9% guidance) tapering gracefully to 2.3% by FY30E. Non-consumables (Seasonal +4.0%–5.0%, Home +4.0%–4.8%) slightly outgrow Consumables (+3.6%–4.3%), edging non-consumables mix from 17.96% (FY25A) to ~18.3% by FY30E.",
        "**Gross Margin (+159 bps Over 5 Years to 32.25%):** FY26E gross margin expands +79 bps to 31.45% (blending 1H's 32.12% incl. Q2 tariff refund with ~30.80% 2H ex-tariff). In FY27E–FY30E, further shrink compression (1.32% -> 1.08% of sales, vs. pre-crisis ~1.1%–1.2%), high-margin DG Media Network expansion ($170M -> $480M), private-fleet supply-chain efficiencies, and non-consumables recovery drive +20–30 bps annual gross margin expansion.",
        "**SG&A & Operating Margin (5.16% FY25A -> 6.85% FY30E):** SG&A ticks up +32 bps to 25.82% in FY26E due to elevated Project Elevate/Renovate depreciation, store utilities/repairs, incentive comp normalization, and FTC legal defense costs, yielding 5.63% FY26E EBIT margin ($2,506.5M) and $7.97 Diluted EPS (within $7.80–$8.00 guidance). Operating leverage on 2.3%–2.8% comps compresses SG&A modestly to 25.40% by FY29E–FY30E, lifting GAAP EBIT margin to 6.00% (FY27E), 6.40% (FY28E), 6.70% (FY29E), and 6.85% (FY30E). Both D&A (~2.52%–2.60% of sales) and Stock-Based Compensation (~0.23% of sales, ~$102M–$120M/yr) remain strictly embedded inside GAAP SG&A/COGS and expensed in EBIT and DCF UFCF.",
        "**Tax Rate, Working Capital & CapEx Discipline:** Effective tax rate steps up permanently from 23.0% (FY25A) to 24.5% across FY26E–FY30E due to the December 31, 2025 expiration of federal WOTC jobs credits (FY2025 Form 10-K, Item 7). CapEx peaks at $1,451.4M in FY26E (3.26% of sales, midpoint of $1.4B–$1.5B guidance) and moderates to 2.80% ($1,459M) by FY30E as the remodel wave matures. SKU rationalization improves inventory DIO from 78.0 days (FY25A) to 69.5 days (FY30E), generating net working capital cash inflows that lift Levered FCF from $1,670.1M (FY26E) to $2,659.0M (FY30E).",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb, marker="•", size=9.1)

    add_chart(doc, "chart_06_same_store_sales_trajectory.png",
              "Figure 6 - Same-Store Sales (Comp %) Recovery vs. Management 2.0%–3.0% Long-Term Framework",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_07_shrink_and_gross_margin.png",
              "Figure 7 - 'Back to Basics' Margin Engine: Inventory Shrink Reduction vs. Gross Margin Recovery",
              "DG FY25 Form 10-K (Note 10), Q2 FY26 Form 10-Q, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_08_operating_margin_bridge.png",
              "Figure 8 - GAAP Operating Margin Rebuild (4.22% FY24A Trough -> 6.85% FY30E) vs. SG&A Ratio",
              "DG FY23–FY25 Form 10-Ks, Long-Term Financial Framework, internal Base Case [ASSUMPTION].")

    # Table 3: Full Consolidated GAAP Income Statement
    is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM 2Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Net Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in fin_cols],
        ["Cost of Goods Sold"] + [fmt_m(ws_is.cell(9, c).value) for c in fin_cols],
        ["  Memo: Shrink in COGS"] + [fmt_m(ws_is.cell(10, c).value) for c in fin_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(12, c).value) for c in fin_cols],
        ["  Gross Margin (%)"] + [fmt_p2(ws_is.cell(13, c).value) for c in fin_cols],
        ["SG&A Expenses (incl. D&A, SBC)"] + [fmt_m(ws_is.cell(14, c).value) for c in fin_cols],
        ["  SG&A % of Sales"] + [fmt_p2(ws_is.cell(15, c).value) for c in fin_cols],
        ["Operating Income (EBIT)"] + [fmt_m(ws_is.cell(16, c).value) for c in fin_cols],
        ["  Operating Margin (%)"] + [fmt_p2(ws_is.cell(17, c).value) for c in fin_cols],
        ["Interest Expense, net & Other"] + [fmt_m(ws_is.cell(18, c).value + ws_is.cell(19, c).value) for c in fin_cols],
        ["Income Before Taxes (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in fin_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(21, c).value) for c in fin_cols],
        ["  Effective Tax Rate (%)"] + [fmt_p(ws_is.cell(22, c).value) for c in fin_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(23, c).value) for c in fin_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(27, c).value:.1f}" for c in fin_cols],
        ["Diluted EPS (GAAP, $)"] + [fmt_d(ws_is.cell(29, c).value) for c in fin_cols],
        ["Dividends per Share ($)"] + [fmt_d(ws_is.cell(30, c).value) for c in fin_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(35, c).value) for c in fin_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_p(ws_is.cell(36, c).value) for c in fin_cols],
        ["GAAP EBITDAR (incl. Rent)"] + [fmt_m(ws_is.cell(38, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows={0, 3, 7, 13, 15, 17, 19}, highlight_rows={7, 15}, font_size=7.3,
                     caption="Table 3 - Consolidated GAAP Income Statement (FY2023A–FY2030E Base Case)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC & D&A strictly embedded per GAAP 10-K).")

    add_chart(doc, "chart_09_ebitda_and_margin.png",
              "Figure 9 - GAAP EBITDA ($B) & Margin Trajectory (SBC Strictly Expensed, FY22A–FY30E)",
              "DG FY23–FY25 Form 10-Ks, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_10_diluted_eps_and_dps.png",
              "Figure 10 - GAAP Diluted EPS Compounding (14.6% 5Y CAGR) & Annual Dividend Trajectory",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance, internal Base Case [ASSUMPTION].")

    add_heading_bar(doc, "4.3 Cash Flow, Balance Sheet Deleveraging & Capital Allocation", level=2)
    add_body_p(doc, "Balance sheet repair was the decisive enabler of Dollar General's equity re-rating over the past twelve months. After Lease-Adjusted Debt / EBITDAR peaked at 3.82x in FY2024A (prompting Moody's downgrade to Baa3 and a temporary buyback halt under the March 2025 Covenant Relief Period), management deployed FY2025's $3,634.5M operating cash flow to retire $1,677.2M of senior notes (including early redemption of $600M 3.875% and $550M 4.625% 2027 notes alongside maturing 2025 notes; FY2025 Form 10-K, Note 5). Consequently, DG now faces zero senior note maturities until May/July 2028 ($1.0B total, of which we model $500M net paydown and $500M refinancing in FY28E), holds $1,589.6M in cash plus $2.18B in undrawn revolving credit availability, and sits at 2.84x Lease-Adjusted Debt / LTM EBITDAR (Q2 FY2026A) — clearing the ~3.0x investment-grade threshold.")

    add_chart(doc, "chart_11_fcf_and_capex.png",
              "Figure 11 - Cash Flow Generation: CFO, Remodel CapEx & Levered Free Cash Flow ($B)",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 CapEx Guidance, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_12_working_capital_days.png",
              "Figure 12 - Working Capital Turnaround: Inventory Days (DIO) vs. Payable Days (DPO)",
              "DG FY23–FY25 Form 10-Ks, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_13_deleveraging_and_ebitdar.png",
              "Figure 13 - Deleveraging Milestone: Funded Debt Paydown & Lease-Adjusted Leverage Below 3.0x IG Target",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 Form 10-Q, internal Base Case [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_profile.png",
              "Figure 14 - Senior Notes Maturity Wall as of Q2 FY2026 (Zero Maturities Until May 2028)",
              "DG Q2 FY2026 Form 10-Q (Note 5, Current and Long-Term Obligations, as of July 31, 2026).")
    add_chart(doc, "chart_15_capital_allocation.png",
              "Figure 15 - Capital Allocation Framework: Remodel CapEx, Dividend ($2.36–$2.70) & Resumed Buybacks",
              "DG FY23–FY25 Form 10-Ks, Q2 FY26 Guidance (up to $700M 2H buybacks), internal Base Case [ASSUMPTION].")

    add_heading_bar(doc, "4.4 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_body_p(doc, "Our single workbook-wide scenario control (`Scenarios!Case`, 1=Bear, 2=Base, 3=Bull) dynamically drives all 9 tabs with verified 0.00 balance sheet and cash tie-out checks across every case:")
    scen_hdr = ["Scenario Comparison", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
    scen_rows = [
        ["Scenario Probability Weight", "20%", "60%", "20%"],
        ["FY26E–FY30E Annual SSS Range", "+1.0% to +1.8%", "+2.3% to +2.8%", "+3.0% to +3.6%"],
        ["FY25A–FY30E Revenue CAGR", "2.43%", "4.05%", "5.00%"],
        ["FY30E Gross Profit Margin", "30.80%", "32.25%", "33.10%"],
        ["FY30E GAAP EBIT Margin", "4.80%", "6.85%", "8.00%"],
        ["FY26E Diluted EPS ($)", "$7.13", "$7.97", "$8.75"],
        ["FY30E Diluted EPS ($)", "$7.89", "$13.51", "$17.49"],
        ["Terminal Growth Rate (g) / Exit Mult", "2.00% / 9.0x", "2.50% / 11.0x", "2.75% / 12.5x"],
        ["Pure DCF Perpetuity Implied Price", "$88.57 (-35.8%)", "$166.85 (+20.9%)", "$215.19 (+56.0%)"],
        ["Blended Scenario Target Price", "$116.48 (-15.6%)", "$166.00 (+20.3%)", "$200.01 (+45.0%)"],
    ]
    add_styled_table(doc, scen_hdr, scen_rows, bold_rows={4, 6, 8, 9}, highlight_rows={9}, font_size=8.2,
                     caption="Table 4 - Bear / Base / Bull Scenario Operating & Valuation Comparison (Verified Model Runs)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")
    add_chart(doc, "chart_17_scenario_ebit_and_eps.png",
              "Figure 17 - Bear / Base / Bull Scenario Operating Margin & Diluted EPS Trajectories (FY26E–FY30E)",
              "DG_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case=1, 2, 3 verified runs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (WACC, DCF, Sensitivities, Comps, Football Field)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "5. Valuation Analysis & 12-Month Price Target", level=1)

    add_heading_bar(doc, "5.1 Gross-Capitalization WACC & ASC 842 Lease Consistency", level=2)
    add_body_p(doc, "We compute Dollar General's discount rate on a strict 3-tranche gross-capitalization basis (Market Cap $30,703.3M + Gross Funded Debt $4,570.8M + Preferred $0.0M = $35,274.1M; weights 87.04% Equity / 12.96% Debt / 0.00% Preferred). Because GAAP EBIT, EBITDA, and DCF UFCF already expense $1.99B–$2.03B of annual store operating lease rent, we strictly exclude $11,202.3M of ASC 842 operating lease liabilities from WACC debt weights, the DCF equity bridge, and all 11 peer Enterprise Values to avoid double-counting. Using the live November 30, 2026 10-Year U.S. Treasury yield (4.923%), a peer-informed defensive discount retail beta of 0.75 (normalizing for DG's idiosyncratic 2023–2024 drawdown that depressed raw 5Y beta to 0.191), a 5.50% US ERP, and a 5.85% BBB/Baa3 pre-tax cost of debt (4.42% after-tax at 24.5% ETR), we derive a WACC of 8.45%.")

    wacc_hdr = ["WACC Component", "Symbol", "Value", "Source / Institutional Basis"]
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury)", "Rf", f"{ws_wacc['C6'].value*100:.2f}%", "Live CBOE ^TNX close (4.923%) on 2026-11-30"],
        ["Peer-Informed Equity Beta", "Beta", f"{ws_wacc['C7'].value:.2f}", "[ASSUMPTION] Discount retail peer beta (DLTR 0.69, FIVE 0.91, TGT 0.93)"],
        ["US Equity Risk Premium", "ERP", f"{ws_wacc['C8'].value*100:.2f}%", "[ASSUMPTION] Institutional Damodaran / Kroll US ERP"],
        ["Cost of Equity (CAPM)", "Ke", f"{ws_wacc['C9'].value*100:.2f}%", "Rf + Beta × ERP = 4.923% + 0.75 × 5.50%"],
        ["Pre-Tax Cost of Debt (BBB / Baa3)", "Kd", f"{ws_wacc['C12'].value*100:.2f}%", "[ASSUMPTION] 10Y UST + ~93 bps IG retail credit spread"],
        ["Marginal / Guided Tax Rate", "t", f"{ws_wacc['C13'].value*100:.2f}%", "FY26E guided ETR post-WOTC expiration"],
        ["After-Tax Cost of Debt", "Kd(1-t)", f"{ws_wacc['C14'].value*100:.2f}%", "5.85% × (1 - 24.50%) = 4.42%"],
        ["Gross-Cap Weights (Equity / Debt / Pref)", "We / Wd", f"{ws_wacc['C23'].value*100:.2f}% / {ws_wacc['C24'].value*100:.2f}%", "Diluted Mkt Cap $30.70B / Gross Funded Debt $4.57B (Sum = 100.0%)"],
        ["Weighted Average Cost of Capital", "WACC", f"{ws_wacc['C29'].value*100:.2f}%", "Single source of discount rate linked to DCF!C18"],
    ]
    add_styled_table(doc, wacc_hdr, wacc_rows, bold_rows={3, 6, 8}, highlight_rows={8}, font_size=8.1,
                     caption="Table 5 - Gross-Capitalization WACC Build (Excl. ASC 842 Operating Leases)",
                     source="DG_Financial_Model_2026-11-30.xlsx (WACC tab); market anchor 2026-11-30.")

    add_heading_bar(doc, "5.2 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivities", level=2)
    add_body_p(doc, "Explicit annual UFCFs ($1,703.6M FY26E rising to $2,603.9M FY30E; SBC strictly expensed) are discounted using the mid-year convention (t = 0.5..4.5), yielding $8,960.3M in PV of explicit cash flows. Applying a 2.50% perpetuity terminal growth rate (strictly below WACC and <=3.5% nominal GDP ceiling) discounted consistently at mid-year (N - 0.5 = 4.5) generates $31,151.9M in PV of Terminal Value and $40,112.1M in Implied Enterprise Value. Deducting $4,570.8M of gross funded debt and adding $1,589.6M of Q2 FY26 cash yields $37,130.9M in Implied Equity Value, or $166.85 per share (+20.9%) on 222.54M TSM diluted shares (220.62M basic + 1.92M unvested RSUs/PSUs; 2.57M options at $163.64 WAEP are out-of-the-money). Note on Terminal Value Diagnostic: PV of TV equals 77.7% of EV — above the 50%–70% mature-company benchmark solely because peak FY26E–FY27E remodel CapEx ($1.45B–$1.49B/yr) depresses near-term FCF relative to steady-state FY30E UFCF. We do not artificially tune WACC or g; notably, our perpetuity TV implies a conservative 9.1x FY30E EV/EBITDA exit multiple, while our Exit Multiple cross-check (11.0x FY30E EBITDA discounted strictly at EOY N = 5.0) yields $188.80/sh (+36.8%).")

    # Table 6: DCF UFCF & Bridge Summary
    dcf_hdr = ["DCF Schedule ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Bridge"]
    dcf_rows = [
        ["Net Sales"] + [fmt_m(ws_dcf.cell(23, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(23, c).value for c in range(3, 8)))],
        ["Operating Income (EBIT; SBC Expensed)"] + [fmt_m(ws_dcf.cell(24, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(24, c).value for c in range(3, 8)))],
        ["NOPAT (EBIT × (1 - 24.5%))"] + [fmt_m(ws_dcf.cell(26, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(26, c).value for c in range(3, 8)))],
        ["Plus: D&A"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(27, c).value for c in range(3, 8)))],
        ["Less: Capital Expenditures"] + [f"({fmt_m(ws_dcf.cell(28, c).value)})" for c in range(3, 8)] + [f"({fmt_m(sum(ws_dcf.cell(28, c).value for c in range(3, 8)))})"],
        ["Less: ΔNWC (+Use / -Source)"] + [fmt_m(ws_dcf.cell(29, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(29, c).value for c in range(3, 8)))],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H30"].value)],
        ["Mid-Year Discount Factor (8.45%)"] + [f"{ws_dcf.cell(34, c).value:.4f}" for c in range(3, 8)] + ["Mid-Year (t-0.5)"],
        ["PV of Explicit UFCF"] + [fmt_m(ws_dcf.cell(35, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf["H35"].value)],
        ["PV of Terminal Value (Perp g=2.50% / N-0.5)", "TV % EV: 77.7%", "Implied 9.1x", "EV: $40,112.1M", "Net Debt: ($2,981.2M)", "Eq Val: $37,130.9M", "$166.85/sh (+20.9%)"],
        ["Cross-Check: Exit Multiple (11.0x EOY N=5.0)", "TV % EV: 80.1%", "Impl g: 3.46%", "EV: $44,996.1M", "Net Debt: ($2,981.2M)", "Eq Val: $42,014.9M", "$188.80/sh (+36.8%)"],
    ]
    add_styled_table(doc, dcf_hdr, dcf_rows, bold_rows={2, 6, 8, 9}, highlight_rows={6, 9}, font_size=7.4,
                     caption="Table 6 - Base Case 5-Year Unlevered Free Cash Flow (UFCF) & Enterprise-to-Equity Bridge",
                     source="DG_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.45%, g 2.50%, 222.54M TSM diluted shares).")

    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 20 - Base Case DCF Enterprise-to-Equity Value Bridge ($166.85/share)",
              "DG_Financial_Model_2026-11-30.xlsx (DCF tab; Funded Debt & Cash per Q2 FY26 10-Q).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - DCF Sensitivity Heatmap: Implied Share Price ($/sh) across WACC & Terminal Growth (g)",
              "DG_Financial_Model_2026-11-30.xlsx (DCF!C59:G63 live SUMPRODUCT matrix; Center = $166.85).")

    # Table 7: 5x5 DCF Sensitivity Matrix
    sens_hdr = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(58, c).value*100:.2f}%" for c in range(3, 8)]
    sens_rows = []
    for r in range(59, 64):
        row_s = [f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [fmt_d(ws_dcf.cell(r, c).value) for c in range(3, 8)]
        sens_rows.append(row_s)
    add_styled_table(doc, sens_hdr, sens_rows, bold_rows={2}, highlight_rows={2}, font_size=8.2,
                     caption="Table 7 - Live-Formula 5×5 DCF Sensitivity Table (WACC ±100 bps vs. Terminal Growth ±50 bps)",
                     source="DG_Financial_Model_2026-11-30.xlsx (DCF!B58:G63; Base Center Cell = $166.85 vs. Spot $137.97).")

    add_heading_bar(doc, "5.3 Comparable Company Analysis (11 Peers on Funded EV Basis)", level=2)
    add_body_p(doc, "We benchmark Dollar General against 11 public discount, dollar, mass-merchant, grocery, and off-price peers on an apples-to-apples Funded EV basis (excluding ASC 842 / IFRS 16 operating leases across all 12 companies; Dollarama DOL.TO converted to USD at 0.7011 CAD/USD). Dollar General's 9.6x LTM Funded EV/EBITDA (9.3x FY26E) and 17.3x FY26E P/E (14.9x FY27E) sit far below the 11-peer medians of 13.1x EV/EBITDA and 19.1x Forward P/E, while offering a top-quartile 6.5% LTM FCF yield (vs. 4.0% median). Reflecting DG's 82% consumables mix and FTC litigation overhang, we apply conservative discounts to peer medians: 11.0x FY26E Funded EV/EBITDA (-2.1x discount -> $165.96/sh) and 18.0x FY27E Forward P/E (-1.1x discount -> $166.25/sh).")

    # Table 8: Full Comps Table from Excel (including mandatory Max/75th/Median/25th/Min + DG Target Row!)
    comp_hdr = ["Company (Ticker)", "Sub-Sector", "Mkt Cap", "Funded EV", "LTM Rev", "GM %", "EBITDA %", "EV/EBITDA", "Fwd P/E", "FCF Yield"]
    comp_rows = []
    for r in range(6, 17):
        comp_rows.append([
            f"{ws_comps.cell(r,1).value} ({ws_comps.cell(r,2).value})",
            ws_comps.cell(r, 3).value,
            f"${ws_comps.cell(r,5).value:,.0f}",
            f"${ws_comps.cell(r,8).value:,.0f}",
            f"${ws_comps.cell(r,9).value:,.0f}",
            fmt_p(ws_comps.cell(r,11).value),
            fmt_p(ws_comps.cell(r,13).value),
            fmt_x(ws_comps.cell(r,14).value),
            fmt_x(ws_comps.cell(r,15).value),
            fmt_p(ws_comps.cell(r,16).value),
        ])
    stat_idxs = set()
    for r in range(18, 23):
        stat_idxs.add(len(comp_rows))
        comp_rows.append([
            ws_comps.cell(r, 1).value, "—", "—", "—", "—",
            fmt_p(ws_comps.cell(r,11).value),
            fmt_p(ws_comps.cell(r,13).value),
            fmt_x(ws_comps.cell(r,14).value),
            fmt_x(ws_comps.cell(r,15).value),
            fmt_p(ws_comps.cell(r,16).value),
        ])
    dg_row_idx = len(comp_rows)
    comp_rows.append([
        "Dollar General (DG — LTM)", "Dollar / Rural",
        f"${ws_comps.cell(24,5).value:,.0f}", f"${ws_comps.cell(24,8).value:,.0f}", f"${ws_comps.cell(24,9).value:,.0f}",
        fmt_p(ws_comps.cell(24,11).value), fmt_p(ws_comps.cell(24,13).value),
        fmt_x(ws_comps.cell(24,14).value), fmt_x(ws_comps.cell(24,15).value), fmt_p(ws_comps.cell(24,16).value),
    ])
    add_styled_table(doc, comp_hdr, comp_rows, bold_rows=stat_idxs | {dg_row_idx}, highlight_rows={13, dg_row_idx}, font_size=7.3,
                     caption="Table 8 - Comparable Company Analysis: Discount, Dollar, Mass-Merchant, Grocery & Off-Price Retail ($M, Funded EV Basis)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance & SEC/SEDAR filings as of 2026-11-30.")

    add_chart(doc, "chart_31_peer_multiples_bar.png",
              "Figure 21 - Peer Valuation Benchmarking: Funded EV/EBITDA & Forward P/E vs. 11-Peer Medians",
              "Yahoo Finance (yfinance) & SEC/SEDAR filings as of 2026-11-30; DG FY26E P/E = 17.3x.")

    add_heading_bar(doc, "5.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_hdr = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base", "vs. Spot"]
    val_rows = []
    for r in range(17, 22):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_d(ws_val.cell(r, 2).value), fmt_d(ws_val.cell(r, 3).value), fmt_d(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value), fmt_d(ws_val.cell(r, 6).value), fmt_p(ws_val.cell(r, 7).value),
        ])
    val_rows.append([
        "BLENDED 12-MONTH PRICE TARGET (ROUNDED: $166.00)",
        fmt_d(ws_val["B24"].value), fmt_d(ws_val["C24"].value), fmt_d(ws_val["D24"].value),
        "100.0%", fmt_d(ws_val["C8"].value), fmt_p(ws_val["C9"].value),
    ])
    add_styled_table(doc, val_hdr, val_rows, bold_rows={0, 1, 2, 5}, highlight_rows={5}, font_size=8.0,
                     caption="Table 9 - Valuation Summary & 12-Month Blended Price Target Reconciliation (Buy Rating >= +15%)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Spot $137.97 as of 2026-11-30).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 - Valuation Football Field (All Three Core Methodologies Converge Around $166/share)",
              "DG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); market close 2026-11-30.")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 23 - Risk / Reward Skew: Bear ($116.48), Base ($166.00), Bull ($200.01) & Expected Value ($162.90)",
              "DG_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; 20%/60%/20% probability weights).")

    add_heading_bar(doc, "5.5 Upcoming 12-Month Catalysts", level=2)
    cats = [
        "**Early December 2026 — Q3 FY2026 Earnings Release:** Key proof point for 2H gross margin expansion ex-tariff refunds, continued shrink compression (<1.35%), positive 4-category comps, initial 2H buyback execution, and management commentary on the FTC pricing lawsuit.",
        "**March 2027 — Q4 FY2026 Results & Initial FY2027 Guidance:** Confirmation that Dollar General crosses the 6.0% operating margin threshold in FY2027E with double-digit EPS growth (~$9.24 Base) after lapping FY26's one-time Q2 tariff refund.",
        "**1H–2H 2027 — FTC / 30-State Pricing Litigation Resolution:** A manageable settlement (benchmarked to Family Dollar's $63M Nov 2026 deal) would clear the single largest legal overhang suppressing DG's valuation multiple.",
        "**Ongoing FY2027 — DG Media Network & Project Elevate Scaling:** Scaling retail media past $250M–$300M and sustaining 3%–6% remodel comp lifts across 4,250 annual remodeled stores.",
    ]
    for c in cats:
        add_bullet_p(doc, c, marker="■", size=9.0)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (BS & CF Extracts)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "Appendix A: Extended Financial Model Statements", level=1)

    bs_hdr = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q2 FY26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_m(ws_bs.cell(7, c).value) for c in fin_cols],
        ["Merchandise Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in fin_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in fin_cols],
        ["Property & Equipment, net"] + [fmt_m(ws_bs.cell(12, c).value) for c in fin_cols],
        ["Operating Lease ROU Assets"] + [fmt_m(ws_bs.cell(13, c).value) for c in fin_cols],
        ["Goodwill & Intangibles, net"] + [fmt_m(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value) for c in fin_cols],
        ["TOTAL ASSETS"] + [fmt_m(ws_bs.cell(17, c).value) for c in fin_cols],
        ["Accounts Payable"] + [fmt_m(ws_bs.cell(22, c).value) for c in fin_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in fin_cols],
        ["Total Gross Funded Debt"] + [fmt_m(ws_bs.cell(43, c).value) for c in fin_cols],
        ["Total ASC 842 Lease Liabilities"] + [fmt_m(ws_bs.cell(45, c).value) for c in fin_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(ws_bs.cell(30, c).value) for c in fin_cols],
        ["TOTAL SHAREHOLDERS' EQUITY"] + [fmt_m(ws_bs.cell(38, c).value) for c in fin_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(40, c).value:.2f}" for c in fin_cols],
        ["Net Funded Debt ($M)"] + [fmt_m(ws_bs.cell(44, c).value) for c in fin_cols],
        ["Lease-Adj. Debt / EBITDAR"] + [f"{ws_bs.cell(48, c).value:.2f}x" for c in fin_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, bold_rows={2, 6, 9, 11, 12, 13, 15}, highlight_rows={6, 15}, font_size=7.3,
                     caption="Table A-1 - Consolidated Balance Sheet & Lease-Adjusted Credit Summary (FY2023A–FY2030E)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = 0.00 across Bear/Base/Bull).")

    cf_hdr = ["Cash Flow Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM 2Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["Net Income (GAAP)"] + [fmt_m(ws_cf.cell(7, c).value) for c in fin_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(8, c).value) for c in fin_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(10, c).value) for c in fin_cols],
        ["Working Capital & Other Non-Cash"] + [fmt_m(ws_cf.cell(17, c).value - ws_cf.cell(7, c).value - ws_cf.cell(8, c).value - ws_cf.cell(10, c).value) for c in fin_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(17, c).value) for c in fin_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(20, c).value) for c in fin_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(24, c).value) for c in fin_cols],
        ["  Levered FCF Margin (%)"] + [fmt_p(ws_cf.cell(25, c).value) for c in fin_cols],
        ["Net Debt Issuances / (Repayments)"] + [fmt_m(ws_cf.cell(28, c).value + ws_cf.cell(29, c).value + ws_cf.cell(30, c).value) for c in fin_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(31, c).value) for c in fin_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(32, c).value) for c in fin_cols],
        ["Net Change in Cash"] + [fmt_m(ws_cf.cell(36, c).value) for c in fin_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(38, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, bold_rows={4, 6, 12}, highlight_rows={4, 6}, font_size=7.3,
                     caption="Table A-2 - Consolidated Statement of Cash Flows & Free Cash Flow (FY2023A–FY2030E)",
                     source="DG_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; Ending Cash ties 0.00 to Balance Sheet).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_bar(doc, "Appendix B: Data Sources & Primary References", level=1)
    refs = [
        ("Dollar General FY2025 Form 10-K (ended Jan 30, 2026; filed Mar 20, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926032325/dg-20260130x10k.htm"),
        ("Dollar General FY2024 Form 10-K (ended Jan 31, 2025; filed Mar 21, 2025)", "https://www.sec.gov/Archives/edgar/data/29534/000155837025003413/dg-20250131x10k.htm"),
        ("Dollar General FY2023 Form 10-K (ended Feb 2, 2024; filed Mar 25, 2024)", "https://www.sec.gov/Archives/edgar/data/29534/000155837024003813/dg-20240202x10k.htm"),
        ("Dollar General Q2 FY2026 Form 10-Q (ended Jul 31, 2026; filed Aug 27, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926101932/dg-20260731x10q.htm"),
        ("Dollar General Q1 FY2026 Form 10-Q (ended May 1, 2026; filed Jun 2, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926069205/dg-20260501x10q.htm"),
        ("Dollar General 2026 Proxy Statement DEF 14A (filed Apr 7, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926040394/tm261322-1_def14a.htm"),
        ("Dollar General Q2 FY2026 Earnings Release Form 8-K Exhibit 99.1 (Aug 27, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926101918/tm2623914d1_ex99.htm"),
        ("Dollar General Form 8-K — FTC & State Partners Lawsuit Disclosure (Oct 26, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926118869/tm2628315d1_8k.htm"),
        ("Dollar General Form 8-K — General Counsel Transition (Aug 28, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926102689/tm2624201d1_ex99.htm"),
        ("Dollar General Form 8-K — Board Resignation Disclosure (Nov 10, 2026)", "https://www.sec.gov/Archives/edgar/data/29534/000110465926125204/tm2629262d1_8k.htm"),
        ("FTC Legal Library — Dollar General Shelf Pricing Litigation (Oct 26 & Nov 20, 2026)", "https://www.ftc.gov/legal-library/browse/cases-proceedings/2623006-x270004-dollar-general-corporation-dollar-general-shelf-pricing"),
        ("SEC EDGAR Company Filings Portal — Dollar General Corp (CIK 0000029534)", "https://www.sec.gov/edgar/browse/?CIK=0000029534"),
    ]
    for title, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• "); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_body_p(doc, "Market Data: Live equity prices, 52-week ranges, peer multiples, CAD/USD FX (0.7011), and 10-Year US Treasury Yield (^TNX = 4.923%) sourced via Yahoo Finance (yfinance) as of November 30, 2026.", size=8.3)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclaimers = [
        ("Draft Status Notice: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon as published research."),
        ("Not Investment Advice: ", "This draft does not constitute personalized investment advice, a recommendation, an offer, or a solicitation to buy, sell, or hold any security, financial product, or instrument. All investments involve risk, including the possible loss of principal."),
        ("Data & Assumption Methodology Notice: ", "Historical financial figures are extracted from primary SEC EDGAR filings cited herein and verified deterministically against XBRL companyfacts. All forward financial projections, scenario paths, WACC inputs, and target multiples represent illustrative internal draft assumptions ([ASSUMPTION]) subject to independent human analyst verification. Any unverified data point is explicitly tagged [UNSOURCED]."),
        ("GAAP vs. Non-GAAP & Lease Basis Disclosure: ", "All Dollar General financial statements are presented on a US GAAP primary basis. Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow. ASC 842 operating lease liabilities ($11,202.3M at Q2 FY26) are excluded from Funded Enterprise Value and WACC consistently across DG and all 11 peers because operating lease rent is already expensed in EBIT and EBITDA, while Lease-Adjusted Debt / EBITDAR is tracked transparently on the Balance Sheet."),
    ]
    for hdr_d, body_d in disclaimers:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r1 = p.add_run(hdr_d); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = NAVY_RGB
        r2 = p.add_run(body_d); r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.color.rgb = GREY_RGB

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Status: PENDING"],
        ["Draft Stage Date / Market Anchor", "November 30, 2026 ($137.97 Close)", "Version: Initiating Coverage Draft v1.0"],
    ]
    add_styled_table(doc, ["Review Gate", "Sign-Off / Placeholder", "Status"], sign_rows, bold_rows={0, 1}, font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX report to {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
