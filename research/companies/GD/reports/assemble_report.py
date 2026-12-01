#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX draft for
General Dynamics Corporation (NYSE: GD) from audited Tasks 1–4 deliverables:
  - research/companies/GD/models/GD_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/GD/reports/GD_Research_Document_2026-11-30.md
  - research/companies/GD/reports/GD_Valuation_Analysis_2026-11-30.md
  - research/companies/GD/reports/charts/*.png (22 verified 300 DPI charts)

Output:
  research/companies/GD/reports/GD_Initiation_Report_2026-11-30.docx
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/GD")
MODEL_PATH = BASE_DIR / "models" / "GD_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports" / "GD_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports" / "GD_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BASE_DIR / "reports" / "charts"
OUT_DOCX = BASE_DIR / "reports" / "GD_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_HEX = "F2F2F2"
DRAFT_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xA6, 0x1C, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'  <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.extend([rFonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` markdown tokens cleanly into native Word runs
    with ZERO raw markdown tokens remaining in output."""
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = paragraph.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            clean_tok = tok.replace("**", "").replace("*", "")
            r = paragraph.add_run(clean_tok)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color


def add_h1(doc: Document, title: str, page_break_before: bool = False) -> None:
    if page_break_before:
        doc.add_page_break()
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(11.5)
        run.font.bold = True
        run.font.color.rgb = STEEL_RGB


def add_h3(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "•", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.2)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char} ")
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def add_chart(doc: Document, img_name: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHART_DIR / img_name
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(1)
    ip.paragraph_format.space_after = Pt(1)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    caption: str | None = None,
    source: str | None = None,
    highlight_rows: set[int] | None = None,
    bold_rows: set[int] | None = None,
    font_size: float = 8.0,
    left_cols: set[int] | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    bold_rows = bold_rows or set()
    left_cols = left_cols if left_cols is not None else {0}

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
    tbl.autofit = True
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_cols else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("*", "").replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_bld = is_hl or (i in bold_rows)
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_cols else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt_clean = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt_clean)
            r.bold = is_bld
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document by '## ' headers."""
    sections: dict[str, list[str]] = {}
    cur = "_HEADER"
    sections[cur] = []
    for ln in md_path.read_text(encoding="utf-8").splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert markdown paragraphs, bullets, ### subheadings, and pipe tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln.startswith("---") or ln.startswith("==="):
            i += 1
            continue
        if ln.startswith("### "):
            add_h3(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            hrows = set()
            while i < n and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                idx_r = len(trows)
                if raw_cells and ("Total" in raw_cells[0] or "BLENDED" in raw_cells[0] or "Combined" in raw_cells[0] or "Consolidated" in raw_cells[0] or "Probability-Weighted" in raw_cells[0]):
                    hrows.add(idx_r)
                elif raw_cells and raw_cells[0].startswith("**"):
                    brows.add(idx_r)
                trows.append(raw_cells[: len(hdrs)])
                i += 1
            src_line = None
            if i < n and lines[i].strip().startswith("*Source:"):
                src_line = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            left_c = {0}
            if len(hdrs) >= 2 and hdrs[1].lower() in ("core business units", "primary overlap with gd", "ticker", "sub-sector"):
                left_c.add(1)
            if len(hdrs) >= 3 and hdrs[2].lower() in ("sub-sector",):
                left_c.add(2)
            if hdrs and hdrs[-1].lower() in ("key growth drivers", "primary segments", "key competitive position vs. general dynamics", "source / basis", "source / methodology"):
                left_c.add(len(hdrs) - 1)
            add_styled_table(doc, hdrs, trows, source=src_line, highlight_rows=hrows, bold_rows=brows, font_size=7.8, left_cols=left_c)
            continue
        if re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^\d+\.\s+", "", ln)
            num_prefix = re.match(r"^(\d+\.)", ln).group(1)
            add_bullet_p(doc, txt, bullet_char=num_prefix)
            i += 1
            continue
        if ln.startswith("- ") or ln.startswith("* ") and not ln.endswith("*"):
            add_bullet_p(doc, ln[2:].strip(), bullet_char="•")
            i += 1
            continue
        if ln.startswith("*") and ln.endswith("*") and len(ln) > 3:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            add_rich_runs(p, ln, base_size=8.3, base_color=MUTED_RGB)
            i += 1
            continue
        add_body_p(doc, ln)
        i += 1


def fmt_c(v) -> str:
    if v is None:
        return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_p(v, dec=1) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{v*100:.{dec}f}%"


def fmt_d(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{v:.1f}x"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    doc = Document()

    # Configure page margins (0.65" left/right -> 7.2" text width; charts capped <= 6.0"!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)
        section.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("General Dynamics Corporation (NYSE: GD)  |  INITIATING COVERAGE — HOLD ($377 PT)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.0)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (Pages 2+)
        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(8.0); r1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        r2 = ftr.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(8.0); r2.font.color.rgb = MUTED_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        ff = section.first_page_footer.paragraphs[0]
        ff.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = ff.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page 1")
        fr.font.name = "Calibri"; fr.font.size = Pt(7.8); fr.font.color.rgb = RED_RGB; fr.bold = True

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft compliance banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)

    c0 = b_tbl.cell(0, 0)
    shade_cell(c0, DRAFT_HEX)
    set_cell_margins(c0, top=28, bottom=28, left=70, right=70)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = RED_RGB

    c1 = b_tbl.cell(1, 0)
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=55, bottom=55, left=90, right=90)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE  |  ")
    r1a.bold = True; r1a.font.name = "Calibri"; r1a.font.size = Pt(13.5); r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("General Dynamics Corporation (NYSE: GD)  |  November 30, 2026")
    r1b.bold = False; r1b.font.name = "Calibri"; r1b.font.size = Pt(11.5); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Spacer
    sp1 = doc.add_paragraph(); sp1.paragraph_format.space_before = Pt(3); sp1.paragraph_format.space_after = Pt(2)

    # Top 2-column grid: Left Rating Box (3.1") | Right Figure 1 Stock Chart (4.0")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_cell = top_tbl.cell(0, 0)
    right_cell = top_tbl.cell(0, 1)
    left_cell.width = Inches(3.15)
    right_cell.width = Inches(4.05)

    # Populate Left Rating Box
    shade_cell(left_cell, GREY_HEX)
    set_cell_margins(left_cell, top=45, bottom=45, left=75, right=75)
    curr_px = float(ws_v["B6"].value)
    tgt_px = float(ws_v["B8"].value)
    tgt_raw = float(ws_v["B7"].value)
    imp_ret = float(ws_v["B9"].value)
    tot_ret = float(ws_v["B11"].value)
    mcap = float(ws_d["C8"].value)
    ev = float(ws_d["C13"].value)
    nd = float(ws_d["G15"].value)

    rating_lines = [
        ("Rating (Standardized):", "HOLD", True, NAVY_RGB),
        ("Price (2026-11-27 Close):", f"${curr_px:.2f}", True, DARK_RGB),
        ("12M Price Target:", f"${tgt_px:.0f} ({imp_ret*100:+.1f}%)", True, NAVY_RGB),
        ("Total Return (incl. 1.75% Div):", f"{tot_ret*100:+.1f}% ($6.36/sh)", False, DARK_RGB),
        ("52-Week Trading Range:", "$306.77 – $400.00", False, DARK_RGB),
        ("Diluted Market Cap:", f"${mcap/1000:.1f}B (${mcap:,.0f}M)", False, DARK_RGB),
        ("Enterprise Value (EV):", f"${ev/1000:.1f}B (${ev:,.0f}M)", False, DARK_RGB),
        ("Net Debt / LTM EBITDA:", f"${nd:,.0f}M (0.39x)", False, DARK_RGB),
        ("Q3 2026 Backlog / ECV:", "$220.3B / $270.7B", True, STEEL_RGB),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", False, MUTED_RGB),
        ("Status / Review Date:", "DRAFT  |  2026-11-30", False, RED_RGB),
    ]
    for idx_rl, (k, v, bld, col_rgb) in enumerate(rating_lines):
        p = left_cell.paragraphs[0] if idx_rl == 0 else left_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.bold = True; rk.font.color.rgb = DARK_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.5 if idx_rl == 0 else 8.2); rv.bold = bld; rv.font.color.rgb = col_rgb

    # Populate Right Figure 1 Stock Chart
    set_cell_margins(right_cell, top=15, bottom=15, left=35, right=15)
    pr_c = right_cell.paragraphs[0]
    pr_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_c.paragraph_format.space_before = Pt(0); pr_c.paragraph_format.space_after = Pt(1)
    pr_c.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.65))
    pr_s = right_cell.add_paragraph()
    pr_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_s.paragraph_format.space_before = Pt(0); pr_s.paragraph_format.space_after = Pt(0)
    rs1 = pr_s.add_run("Source: Yahoo Finance (2024-11-27 to 2026-11-27); internal draft PT ($377).")
    rs1.italic = True; rs1.font.name = "Calibri"; rs1.font.size = Pt(7.0); rs1.font.color.rgb = MUTED_RGB

    # Section bar
    sp2 = doc.add_paragraph(); sp2.paragraph_format.space_before = Pt(2); sp2.paragraph_format.space_after = Pt(2)
    sb_tbl = doc.add_table(rows=1, cols=1)
    sb_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(sb_tbl)
    sbc = sb_tbl.cell(0, 0)
    shade_cell(sbc, SUB_HEX)
    set_cell_margins(sbc, top=26, bottom=26, left=75, right=75)
    sbp = sbc.paragraphs[0]
    sbp.paragraph_format.space_before = Pt(0); sbp.paragraph_format.space_after = Pt(0)
    sbr = sbp.add_run("INITIATING COVERAGE — HOLD  |  RECORD $220.3B BACKLOG & GULFSTREAM INFLECTION BROADLY PRICED IN AT ~19x FWD P/E")
    sbr.bold = True; sbr.font.name = "Calibri"; sbr.font.size = Pt(9.0); sbr.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiate at HOLD with $377 PT (+3.8% Price Upside / +5.5% Total Return).** We initiate coverage on General Dynamics Corporation (NYSE: GD) with a HOLD rating and $377 12-month Price Target (blended $376.63: 50% DCF Perpetuity at $362.20, 25% EV/FY27E EBITDA at $396.48, 25% FY27E P/E at $385.64). While GD is executing an impressive multi-segment earnings inflection (FY25–30E EPS CAGR +11.1% [ASSUMPTION]), trading at $363.36 (15.0x LTM EV/EBITDA, 18.4x FY27E P/E) already discounts ~11.8% terminal EBIT margins and sustained submarine throughput, leaving balanced near-term risk/reward (Bear $298 / Base $377 / Bull $450).",
        "**Historic $220.3B Backlog (+100.6% YoY) Anchors Multi-Decade Naval Visibility.** Q3 2026 orders exploded to $98.8B (6.8x book-to-bill; 8.5x defense) on $71.6B of Virginia- and Columbia-class nuclear submarine awards, doubling backlog to $220.3B ($270.7B Total ECV) and lifting Marine Systems backlog to $146.9B (~7.8x LTM Marine sales). Marine Q3 revenue jumped +21.1% YoY with margin expanding +80 bps to 7.9% (mid-7% baseline ex-Block IV catch-up); we project steady expansion toward 8.8% by FY30E [ASSUMPTION], while monitoring skilled-labor and 2028 lead-Columbia delivery execution.",
        "**Gulfstream G700/G800 Supercycle Drives Aerospace Margin Inflection Toward 16.8%.** Following G800 FAA certification (April 2025; 33rd delivered Q3 2026) and the 100th G700 delivery (Q2 2026), Aerospace 9M 2026 operating margin expanded +110 bps YoY to 14.7% on 1.4x book-to-bill ($25.4B backlog). Lower post-G800 R&D ($486M FY25 vs. $565M FY24), Savannah learning-curve absorption, and high-margin MRO/FBO services (>3,000 installed fleet) underpin our 16.8% FY30E margin forecast [ASSUMPTION].",
        "**Fortress Balance Sheet (0.39x Net Leverage), EO 14372 CapEx & Jan 2027 CEO Handover.** 9M 2026 FCF surged +60.5% YoY to $4,827M (137% of Net Income), slashing Net Debt to $2,628M (0.39x LTM EBITDA). Under Executive Order 14372, GD is prioritizing elevated shipyard CapEx (~$1.55B–$1.63B/yr FY26E–27E) and its 35-year Dividend Aristocrat streak ($6.36/sh, 1.75% yield) while capping buybacks strictly to dilution offset. Incoming CEO Danny Deep takes the helm Jan 1, 2027 (Phebe Novakovic transitioning to Executive Chairman); a pullback <=$328/sh or faster Marine margin breakout (>8.5%) would trigger an upgrade to BUY.",
    ]
    sp3 = doc.add_paragraph(); sp3.paragraph_format.space_before = Pt(2); sp3.paragraph_format.space_after = Pt(1)
    for b in p1_bullets:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Inches(0.20)
        p_b.paragraph_format.first_line_indent = Inches(-0.13)
        p_b.paragraph_format.space_before = Pt(0)
        p_b.paragraph_format.space_after = Pt(2.0)
        p_b.paragraph_format.line_spacing = 1.05
        rb = p_b.add_run("■ ")
        rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(8.1); rb.font.color.rgb = NAVY_RGB
        add_rich_runs(p_b, b, base_size=8.1)

    # Bottom Page 1 Financial & Valuation Summary Table (FY2023A-FY2027E)
    p1_cols = [3, 4, 5, 6, 7, 8]  # FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E
    p1_hdrs = ["Summary Metrics ($M, except EPS & x)"] + [ws_is.cell(5, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_c(ws_is.cell(8, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Earnings / EBIT ($M)"] + [fmt_c(ws_is.cell(17, c).value) for c in p1_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in p1_cols],
        ["GAAP EBITDA — SBC Expensed ($M)"] + [fmt_c(ws_is.cell(38, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is.cell(31, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_c(ws_cf.cell(37, c).value) for c in p1_cols],
        ["P/E Ratio (at $363.36)"] + [fmt_x(curr_px / float(ws_is.cell(31, c).value)) for c in p1_cols],
        ["EV / EBITDA (at $102.1B EV)"] + [fmt_x(ev / float(ws_is.cell(38, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        source="GD FY2025 Form 10-K, Q3 2026 Form 10-Q, GD_Financial_Model_2026-11-30.xlsx (Case = 2 Base [ASSUMPTION]; SBC strictly expensed).",
        highlight_rows={0, 5}, bold_rows={2, 4, 6}, font_size=7.6, left_cols={0}
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_h1(doc, "Table of Contents", page_break_before=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "*Note: Table of Contents fields update automatically upon PDF export / opening in Microsoft Word or LibreOffice. Report structure overview below:*", size=8.5)
    toc_guide = [
        ["Page 1", "Initiating Coverage Tear Sheet — Rating Box, Figure 1, Executive Thesis Bullets & Summary Financials"],
        ["Section 1", "Investment Thesis, Key Debate Pillars & Risk Framework (12 Balanced Risks Across 4 Categories)"],
        ["Section 2", "Company 101 — Business Overview, 125-Year History, Leadership & Governance, Products, Customers, Industry, Competition & TAM"],
        ["Section 3", "Financial Analysis, 5-Year Projection Assumptions (FY2026E–FY2030E) & Bear/Base/Bull Scenarios"],
        ["Section 4", "Multi-Methodology Valuation Analysis — Gross-Cap WACC, EOY DCF, Live 5×5 Sensitivities, Hybrid Peer Comps & Football Field"],
        ["Appendix A", "Extended 9-Year Integrated Financial Model Schedules (IS, Segment Detail, Balance Sheet, Cash Flow)"],
        ["Appendix B", "Data Sources & Primary SEC EDGAR References (Clickable Hyperlinks)"],
        ["Appendix C", "Mandatory Disclosures, Draft Status Notice & Analyst Sign-Off Block"],
    ]
    add_styled_table(doc, ["Section", "Contents Overview"], toc_guide, font_size=8.5, left_cols={0, 1})

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_h1(doc, "1. Investment Thesis & Key Risks", page_break_before=True)
    add_body_p(
        doc,
        "We initiate coverage of **General Dynamics Corporation (NYSE: GD)** with a **HOLD** rating and a **12-month Price Target of $377** (blended unrounded **$376.63**), representing **+3.8% price appreciation** and **+5.5% total expected return** inclusive of its **$6.36** annualized dividend (1.75% yield, 35 consecutive annual increases). General Dynamics represents a rare institutional compounder pairing sovereign U.S. nuclear submarine deterrence with the world's premier ultra-long-range business aviation franchise (Gulfstream). However, following a strong multi-year re-rating to **$363.36** (`15.0x` LTM EV/EBITDA, `18.4x` FY2027E P/E), our DCF (`$362.20` at `8.25%` WACC / `2.75%` `g`) and hybrid peer comps (`$396.48` EV/EBITDA; `$385.64` P/E) indicate that GD's operational inflection is fairly reflected in the current share price."
    )
    add_h2(doc, "Four Core Investment Thesis Pillars")
    thesis_pillars = [
        "**Pillar 1 — Unmatched $220.3B Backlog & Sovereign Submarine Monopoly/Duopoly:** Q3 2026 marked an extraordinary inflection in multi-decade revenue visibility as GD booked **$98.8 billion** in new orders (**6.8x** consolidated book-to-bill; **8.5x** defense), propelled by **$71.6 billion** of Virginia-class SSN and Columbia-class SSBN nuclear submarine contracts. Marine Systems backlog surged to **$146.9 billion** (~7.8 years of LTM Marine revenue), while consolidated Total Estimated Contract Value reached **$270.7 billion**. As Electric Boat retires its legacy Virginia Block IV lot and scales toward sustained production of 1 Columbia + up to 2 Virginia submarines per year (backed by Navy Supplier Development Funding and GD shipyard CapEx), we forecast Marine Systems expanding from **$16.7B** (FY25A) to **$24.7B** (FY30E) with operating margins recovering from **7.0%** to **8.8%** `[ASSUMPTION]`.",
        "**Pillar 2 — Gulfstream Clean-Sheet Supercycle & Margin Expansion Toward 16.8%:** After nearly two decades of clean-sheet R&D investment, Gulfstream is harvesting the financial payoff of an all-new large-cabin lineup: the **100th G700** delivered in Q2 2026 and the **33rd G800** delivered in Q3 2026 following April 2025 FAA certification. Aerospace operating margin expanded **+110 bps YoY in 9M 2026 to 14.7%** (`14.5%` Q3 2026) while Aerospace book-to-bill stayed robust at **1.4x** (`$25.4B` backlog). As Savannah completion efficiency improves, R&D normalizes post-G800 (`$486M` FY25 vs. `$565M` FY24), and the upcoming **G400** (large-cabin) and **G300** (super-midsize) open fresh whitespace, we model Aerospace revenue scaling to **$18.8B** at a **16.8%** margin by FY2030E `[ASSUMPTION]`.",
        "**Pillar 3 — NATO European Rearmament (GDELS + Munitions) & Record Mission Systems Bookings:** Combat Systems (`14.1%` LTM margin) is successfully offsetting U.S. Army M10 Booker termination drag via booming European NATO demand—**GDELS revenue jumped +28% YoY in Q3 2026** on Piranha and Eagle vehicle programs—and OTS 155mm artillery/missile motor-case production (`+$343M` YoY in 9M 2026). Simultaneously, Technologies (`$19.4B` backlog, `$51.1B` ECV) posted the **highest single-quarter and 9-month orders in Mission Systems history** in Q3 2026 across SDA proliferated LEO space ground architecture, NSA Type 1 encryption, and submarine tactical systems.",
        "**Pillar 4 — Fortress Balance Sheet (0.39x Net Leverage), 137% FCF Conversion & EO 14372 Discipline:** 9M 2026 FCF surged **+60.5% YoY to $4,827M** (137.4% of GAAP Net Income) as Gulfstream inventory unwound and customer advances climbed to `$11.1B`. Management repaid `$1.0B` of maturing notes YTD, slashing Net Debt to just **$2,628M** (**0.39x** LTM EBITDA) and putting GD on track to cross into a **net cash position by FY2027E** (`-$815M` Net Debt). Under Executive Order 14372 (Jan 7, 2026), GD's proactive CapEx ramp (`~$1.55B–$1.63B/yr` FY26E–27E) and dilution-offset buyback policy (`~$700M/yr`) insulate its 35-year Dividend Aristocrat streak from political intervention.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, bullet_char="■")

    add_chart(doc, "chart_05_backlog_and_ecv_evolution.png", "Figure 5 - Record $220.3B Backlog (+100.6% YoY) & $270.7B Total ECV by Segment", "GD Q4 2025 & Q3 2026 Earnings Releases (Exhibit H, filed 2026-01-28 & 2026-10-30).")

    add_h2(doc, "Why HOLD (Not BUY) & What Would Change Our View")
    add_body_p(
        doc,
        "Despite stellar fundamentals, three disciplined considerations keep us at **HOLD** at `$363.36`: **(1) Full Valuation:** At `15.0x` LTM EV/EBITDA and `18.4x` FY2027E P/E, our Base DCF (`$362.20`) sits flat vs. market, leaving only `+3.8%` blended upside to `$377`—well shy of our `+15%` BUY hurdle; **(2) Near-Term CapEx & Margin Execution:** Elevated submarine facilitization CapEx (`~$1.55B–$1.63B/yr` FY26E–27E) trims explicit near-term UFCF, while Marine baseline margins (`~7.5%`) must prove sustained progress toward `8.5%+` ahead of 2028 lead-Columbia delivery; and **(3) Leadership Transition:** Incoming CEO **Danny Deep** assumes the helm on January 1, 2027 as longtime CEO Phebe Novakovic transitions to Executive Chairman. **Upgrade to BUY** on a pullback `<= $328/sh` or Marine margins breaking `>8.5%`; **Downgrade to SELL** if submarine bottlenecks resurface (`<6.5%` Marine margins) or corporate jet book-to-bill drops below `0.8x`."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Task 1 Prose Embedded Verbatim with Inline Charts)
    # =========================================================================
    add_h1(doc, "2. Company 101 — Business, Management, Industry & Competitive Landscape", page_break_before=True)
    res_secs = parse_md_sections(RESEARCH_MD)
    sec_chart_map = {
        "4. PRODUCTS & SERVICES": ("chart_07_gulfstream_deliveries_and_aero_margin.png", "Figure 7 - Gulfstream Delivery Supercycle & Aerospace Margin Inflection (FY2022A–FY2030E)", "GD Q4 2025 & Q3 2026 Earnings Releases; internal draft model [ASSUMPTION]."),
        "5. CUSTOMERS & GO-TO-MARKET": ("chart_08_revenue_by_customer_and_contract.png", "Figure 8 - Revenue Mix by Sovereign/Commercial Customer & Contract Type", "GD Q3 2026 Form 10-Q (Note B, filed 2026-10-30) & FY2025 Form 10-K (Note B)."),
    }
    for sec_title, sec_lines in res_secs.items():
        if sec_title in ("_HEADER", "10. DATA SOURCES & REFERENCES"):
            continue
        add_h2(doc, sec_title)
        render_md_lines(doc, sec_lines)
        if sec_title in sec_chart_map:
            fn, cap, src = sec_chart_map[sec_title]
            add_chart(doc, fn, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_h1(doc, "3. Financial Analysis, 5-Year Projections & Scenario Analysis", page_break_before=True)

    add_h2(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 2026A)")
    add_body_p(
        doc,
        "Between FY2022A and LTM Q3 2026A, General Dynamics accelerated consolidated revenue from **$39,407M** to **$56,520M** (+43.4% cumulative growth), propelled by concurrent inflection in Marine Systems (`$11,040M` to `$18,781M`, +70.1%) and Aerospace (`$8,567M` to `$14,128M`, +64.9%). Consolidated GAAP EBIT rose from **$4,211M** (`10.7%` margin) in FY2022A—troughing temporarily at `10.0%`–`10.1%` in FY2023–FY2024 amid Gulfstream G700 certification delays and Virginia Block IV shipyard supplier issues—before inflecting back to **$5,356M** (`10.2%`) in FY2025A and **$5,859M** (`10.4%` LTM; **`10.5%` in 9M 2026**). Diluted EPS expanded from **$12.19** (FY2022A) to **$15.45** (FY2025A) and **$17.01** (`LTM Q3 2026A`), while levered FCF nearly doubled from **$3,196M** (FY2024A) to **$5,779M** (`LTM Q3 2026A`, `124%` of Net Income)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "GD FY2023/FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft model (Case = 2 Base [ASSUMPTION]).")

    # Table: Consolidated Income Statement (FY2022A-FY2030E, 9 annual cols + LTM)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(5, c).value.replace("FY20", "'").replace("LTM Q3 26A", "LTM 3Q26") for c in is_cols]
    is_table_rows = [
        ["Products Revenue"] + [fmt_c(ws_is.cell(6, c).value) for c in is_cols],
        ["Services Revenue"] + [fmt_c(ws_is.cell(7, c).value) for c in is_cols],
        ["Total Revenue"] + [fmt_c(ws_is.cell(8, c).value) for c in is_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in is_cols],
        ["Total Operating Costs (COGS)"] + [fmt_c(ws_is.cell(12, c).value) for c in is_cols],
        ["Gross Profit"] + [fmt_c(ws_is.cell(13, c).value) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(14, c).value) for c in is_cols],
        ["G&A Expenses (incl. SBC)"] + [fmt_c(ws_is.cell(15, c).value) for c in is_cols],
        ["GAAP Operating Earnings (EBIT)"] + [fmt_c(ws_is.cell(17, c).value) for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(18, c).value) for c in is_cols],
        ["Interest, Net"] + [fmt_c(ws_is.cell(21, c).value) for c in is_cols],
        ["Other Income / (Expense), Net"] + [fmt_c(ws_is.cell(22, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_c(ws_is.cell(23, c).value) for c in is_cols],
        ["Income Tax Provision"] + [fmt_c(ws_is.cell(24, c).value) for c in is_cols],
        ["GAAP Net Income"] + [fmt_c(ws_is.cell(26, c).value) for c in is_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(29, c).value:.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is.cell(31, c).value) for c in is_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_c(ws_is.cell(38, c).value) for c in is_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_p(ws_is.cell(39, c).value) for c in is_cols],
        ["Memo: Stock-Based Comp (Expensed)"] + [fmt_c(ws_is.cell(40, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_table_rows,
        caption="Table 1 - Consolidated GAAP Income Statement (FY2022A–FY2030E, Base Case [ASSUMPTION])",
        source="GD FY2023 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q, GD_Financial_Model_2026-11-30.xlsx (Income Statement tab).",
        highlight_rows={2, 8, 14, 16}, bold_rows={5, 12, 17}, font_size=6.9, left_cols={0}
    )

    add_h2(doc, "3.2 Segment Revenue, Geographic Mix & Margin Drivers [ASSUMPTION]")
    add_body_p(
        doc,
        "Our Base Case 5-year projection (`Case = 2`) anchors FY2026E directly on management's raised October 30, 2026 guidance (**$56.5B–$56.8B** revenue, `~10.5%` operating margin, `$17.20–$17.30` diluted EPS): we project FY2026E revenue of **$56,842M** (+8.2% YoY), GAAP EBIT of **$5,987M** (`10.5%`), and Diluted EPS of **$17.42** (modestly above guidance on Q4 Gulfstream delivery seasonality). From FY2025A to FY2030E, consolidated revenue compounds at **+6.2% CAGR** to **$71,088M**, driven by: (1) **Aerospace (+7.5% CAGR to $18,799M)** as Gulfstream deliveries rise from 158 (FY25A) to 204 units (FY30E) across G700/G800/G400/G300 with segment margins expanding **+350 bps** from `13.3%` to `16.8%`; (2) **Marine Systems (+8.1% CAGR to $24,691M)** converting its `$146.9B` backlog with margins expanding **+180 bps** from `7.0%` to `8.8%`; (3) **Combat Systems (+3.8% CAGR to $11,152M)** at elite `13.9%–14.5%` margins powered by GDELS Europe and OTS munitions; and (4) **Technologies (+4.1% CAGR to $16,445M)** expanding margins from `9.5%` to `9.9%` on record Mission Systems C5ISR bookings."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Operating Segment (Stacked Area, FY2022A–FY2030E)", "GD FY2023/FY2025 Form 10-Ks (Note O), internal draft Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Customer Location, FY2022A–FY2030E)", "GD FY2023/FY2025 Form 10-Ks (Note O), internal draft Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_06_segment_operating_margins.png", "Figure 6 - Segment Operating Margin Expansion Pathway (FY2022A–FY2030E)", "GD FY2023/FY2025 Form 10-Ks, Q3 2026 Form 10-Q, internal draft Revenue Model [ASSUMPTION].")

    # Segment Revenue & Operating Earnings Table (FY23A-FY30E)
    sg_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    sg_hdrs = ["Segment Financial Summary ($M)"] + [ws_rev.cell(5, c).value.replace("FY20", "'").replace("LTM Q3 26A", "LTM 3Q26") for c in sg_cols]
    sg_rows = [
        ["Aerospace Revenue"] + [fmt_c(ws_rev.cell(8, c).value) for c in sg_cols],
        ["  Aerospace Operating Margin (%)"] + [fmt_p(ws_rev.cell(34, c).value) for c in sg_cols],
        ["Marine Systems Revenue"] + [fmt_c(ws_rev.cell(14, c).value) for c in sg_cols],
        ["  Marine Operating Margin (%)"] + [fmt_p(ws_rev.cell(36, c).value) for c in sg_cols],
        ["Combat Systems Revenue"] + [fmt_c(ws_rev.cell(20, c).value) for c in sg_cols],
        ["  Combat Operating Margin (%)"] + [fmt_p(ws_rev.cell(38, c).value) for c in sg_cols],
        ["Technologies Revenue"] + [fmt_c(ws_rev.cell(25, c).value) for c in sg_cols],
        ["  Technologies Operating Margin (%)"] + [fmt_p(ws_rev.cell(40, c).value) for c in sg_cols],
        ["Total Consolidated Revenue"] + [fmt_c(ws_rev.cell(28, c).value) for c in sg_cols],
        ["Total Consolidated EBIT"] + [fmt_c(ws_rev.cell(42, c).value) for c in sg_cols],
        ["  Consolidated EBIT Margin (%)"] + [fmt_p(ws_rev.cell(43, c).value) for c in sg_cols],
    ]
    add_styled_table(
        doc, sg_hdrs, sg_rows,
        caption="Table 2 - Operating Segment Revenue & Margin Projections (FY2023A–FY2030E, Base Case [ASSUMPTION])",
        source="GD Form 10-K/10-Q segment disclosures, GD_Financial_Model_2026-11-30.xlsx (Revenue Model tab).",
        highlight_rows={8, 9}, bold_rows={0, 2, 4, 6, 10}, font_size=7.2, left_cols={0}
    )

    add_h2(doc, "3.3 Profitability, Cash Flow Generation, CapEx & Balance Sheet Strength")
    add_body_p(
        doc,
        "Consolidated GAAP EBIT margin expands **+160 bps** from `10.2%` (FY2025A) to **`11.8%`** (FY2030E), while GAAP EBITDA margin (SBC expensed) expands from `12.0%` to **`13.5%`**. Cash generation is a hallmark of the GD story: we project cumulative 5-year Levered Free Cash Flow (FY2026E–FY2030E) of **$30,516M** (`102%` average conversion of GAAP Net Income), even after absorbing elevated Electric Boat shipyard/automation CapEx of **$1,552M** (`2.73%` of revenue) in FY2026E and **$1,628M** (`2.68%`) in FY2027E under EO 14372 commitments. Scheduled fixed-rate note maturities (`$1,250M` in 2027, `$1,000M` in 2028, `$1,000M` in 2030) are retired organically out of excess cash, transitioning GD from **$2,628M** Net Debt (`0.39x` LTM EBITDA at Q3 2026) to **-$815M Net Cash** by FY2027E and **-$10,321M Net Cash** by FY2030E—creating substantial optionality for accelerated buybacks once EO 14372 parameters stabilize."
    )

    add_chart(doc, "chart_09_ebit_ebitda_margins.png", "Figure 9 - Consolidated Profitability Margin Profile (FY2022A–FY2030E, SBC Expensed)", "GD SEC 10-Ks, internal draft Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_10_diluted_eps_and_dps.png", "Figure 10 - GAAP Diluted EPS (+11.1% FY25–30E CAGR) & Dividend Aristocrat DPS", "GD SEC 10-Ks, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_fcf_and_conversion.png", "Figure 11 - Cash Flow Generation, CapEx & FCF Conversion (FY2022A–FY2030E)", "GD SEC 10-Ks, Q3 2026 Form 10-Q, internal Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_12_capex_and_rd_intensity.png", "Figure 12 - Capital Expenditure Ramp (EO 14372) vs. Company-Sponsored R&D Intensity", "GD FY2025 10-K Note A, Q3 2026 Earnings Call, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_deleveraging.png", "Figure 13 - Fortress Balance Sheet: Deleveraging to Net Cash by FY2027E", "GD SEC 10-Ks, Q3 2026 Form 10-Q (Note H), internal Balance Sheet [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_ladder.png", "Figure 14 - Fixed-Rate Senior Notes Maturity Ladder (As of Q3 2026; $4,388M Cash)", "GD Q3 2026 Form 10-Q (Note H, filed 2026-10-30).")
    add_chart(doc, "chart_16_roic_and_roe_profile.png", "Figure 16 - Capital Efficiency: ROIC & ROE vs. 8.25% WACC Hurdle (FY2022A–FY2030E)", "GD SEC 10-Ks, internal draft Balance Sheet & WACC tabs [ASSUMPTION].")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis (`Scenarios` Tab)")
    add_body_p(
        doc,
        "Our workbook features a single live `Case` selector (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`) governing all operating statements and DCF outputs simultaneously with **0.00 Balance Sheet and Cash Tie-Out errors across all three scenarios**:"
    )
    sc_rows_tbl = [
        ["FY2030E Total Revenue ($M)", fmt_c(ws_sc["B92"].value), fmt_c(ws_sc["C92"].value), fmt_c(ws_sc["D92"].value)],
        ["FY2025A–FY2030E Revenue CAGR (%)", fmt_p(ws_sc["B93"].value), fmt_p(ws_sc["C93"].value), fmt_p(ws_sc["D93"].value)],
        ["FY2030E GAAP EBIT Margin (%)", fmt_p(ws_sc["B94"].value), fmt_p(ws_sc["C94"].value), fmt_p(ws_sc["D94"].value)],
        ["FY2030E GAAP EBITDA ($M, SBC Expensed)", fmt_c(ws_sc["B95"].value), fmt_c(ws_sc["C95"].value), fmt_c(ws_sc["D95"].value)],
        ["FY2030E GAAP Diluted EPS ($)", fmt_d(ws_sc["B96"].value), fmt_d(ws_sc["C96"].value), fmt_d(ws_sc["D96"].value)],
        ["Cumulative 5Y Levered FCF (FY26E–30E, $M)", fmt_c(ws_sc["B97"].value), fmt_c(ws_sc["C97"].value), fmt_c(ws_sc["D97"].value)],
        ["Terminal Growth Rate (g) / Exit Multiple", "2.25% / 13.0x", "2.75% / 14.5x", "3.25% / 16.0x"],
        ["Implied Blended Share Price ($)", fmt_d(ws_sc["B98"].value), fmt_d(ws_sc["C98"].value), fmt_d(ws_sc["D98"].value)],
    ]
    add_styled_table(
        doc, ["Scenario Metric", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"],
        sc_rows_tbl,
        caption="Table 3 - Bear / Base / Bull Scenario Operating & Valuation Comparison [ASSUMPTION]",
        source="GD_Financial_Model_2026-11-30.xlsx (Scenarios tab; verified via LibreOffice across all 3 cases).",
        highlight_rows={7}, bold_rows={0, 2, 4, 5}, font_size=8.2, left_cols={0}
    )
    add_chart(doc, "chart_15_scenario_comparison.png", "Figure 15 - Bear / Base / Bull Operating Scenario Comparison (FY2030E Outputs)", "GD_Financial_Model_2026-11-30.xlsx (Scenarios tab [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 Prose + Tables + Valuation Charts)
    # =========================================================================
    add_h1(doc, "4. Valuation Analysis & 12-Month Price Target", page_break_before=True)
    val_secs = parse_md_sections(VALUATION_MD)
    val_chart_map = {
        "3. DISCOUNTED CASH FLOW (DCF) VALUATION": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 17 - DCF Sensitivity Matrix ($/sh): WACC vs. Terminal Growth (Base = $362.20)", "GD_Financial_Model_2026-11-30.xlsx (DCF!B55:G60 live SUMPRODUCT grid)."),
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 18 - DCF Perpetuity Value Bridge: Enterprise Value to Implied Equity Value ($B)", "GD_Financial_Model_2026-11-30.xlsx (DCF tab; WACC 8.25%, g 2.75%, EOY t=5.0)."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS (HYBRID DEFENSE PRIME & BUSINESS AVIATION PEERS)": [
            ("chart_30_peer_multiples_comparison.png", "Figure 19 - Hybrid Defense Prime & Business Aviation Trading Multiples (2026-11-27)", "Yahoo Finance (2026-11-27 close; BBD-B.TO converted @ CADUSD=0.7006); Comparable Companies tab."),
            ("chart_31_peer_margin_vs_multiple_scatter.png", "Figure 20 - Relative Valuation Map: LTM EBITDA Margin vs. EV/LTM EBITDA", "Yahoo Finance (2026-11-27 close), Comparable Companies tab."),
        ],
        "5. VALUATION RECONCILIATION, FOOTBALL FIELD & SCENARIO ANALYSIS": [
            ("chart_32_valuation_football_field.png", "Figure 21 - General Dynamics Valuation Football Field (Multi-Methodology Summary)", "GD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab)."),
            ("chart_33_scenario_implied_prices.png", "Figure 22 - Scenario Implied Share Prices: Bear ($298) / Base ($377) / Bull ($450)", "GD_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs)."),
        ],
    }
    for sec_title, sec_lines in val_secs.items():
        if sec_title == "_HEADER":
            continue
        add_h2(doc, sec_title)
        render_md_lines(doc, sec_lines)
        if sec_title in val_chart_map:
            for fn, cap, src in val_chart_map[sec_title]:
                add_chart(doc, fn, cap, src)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Balance Sheet & Cash Flow)
    # =========================================================================
    add_h1(doc, "Appendix A: Extended Financial Model Schedules", page_break_before=True)
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value.replace("FY20", "'").replace("LTM Q3 26A", "Q3 26A") for c in is_cols]
    bs_rows = [
        ["Cash & Equivalents"] + [fmt_c(ws_bs.cell(6, c).value) for c in is_cols],
        ["Accounts Receivable"] + [fmt_c(ws_bs.cell(7, c).value) for c in is_cols],
        ["Unbilled Receivables"] + [fmt_c(ws_bs.cell(8, c).value) for c in is_cols],
        ["Inventories"] + [fmt_c(ws_bs.cell(9, c).value) for c in is_cols],
        ["Total Current Assets"] + [fmt_c(ws_bs.cell(11, c).value) for c in is_cols],
        ["Net PP&E"] + [fmt_c(ws_bs.cell(12, c).value) for c in is_cols],
        ["Goodwill & Intangibles"] + [fmt_c((ws_bs.cell(13, c).value or 0) + (ws_bs.cell(14, c).value or 0)) for c in is_cols],
        ["Total Assets"] + [fmt_c(ws_bs.cell(16, c).value) for c in is_cols],
        ["Short-Term & Current Debt"] + [fmt_c(ws_bs.cell(17, c).value) for c in is_cols],
        ["Accounts Payable"] + [fmt_c(ws_bs.cell(18, c).value) for c in is_cols],
        ["Customer Advances & Deposits"] + [fmt_c(ws_bs.cell(19, c).value) for c in is_cols],
        ["Total Current Liabilities"] + [fmt_c(ws_bs.cell(21, c).value) for c in is_cols],
        ["Long-Term Debt"] + [fmt_c(ws_bs.cell(22, c).value) for c in is_cols],
        ["Total Liabilities"] + [fmt_c(ws_bs.cell(25, c).value) for c in is_cols],
        ["Total Shareholders' Equity"] + [fmt_c(ws_bs.cell(31, c).value) for c in is_cols],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(33, c).value:.2f}" for c in is_cols],
        ["Total Gross Financial Debt"] + [fmt_c(ws_bs.cell(36, c).value) for c in is_cols],
        ["Net Debt / (Net Cash)"] + [fmt_c(ws_bs.cell(37, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        caption="Table A1 - Consolidated Balance Sheet (FY2022A–FY2030E, Base Case [ASSUMPTION])",
        source="GD SEC 10-Ks, Q3 2026 Form 10-Q (Oct 4, 2026), GD_Financial_Model_2026-11-30.xlsx (Balance Sheet tab).",
        highlight_rows={7, 14, 15, 17}, bold_rows={4, 11, 13, 16}, font_size=6.8, left_cols={0}
    )

    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value.replace("FY20", "'").replace("LTM Q3 26A", "LTM 3Q26") for c in is_cols]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_c(ws_cf.cell(6, c).value) for c in is_cols],
        ["Total D&A"] + [fmt_c((ws_cf.cell(7, c).value or 0) + (ws_cf.cell(8, c).value or 0)) for c in is_cols],
        ["Stock-Based Compensation"] + [fmt_c(ws_cf.cell(9, c).value) for c in is_cols],
        ["Working Capital & Other CFO"] + [fmt_c((ws_cf.cell(10, c).value or 0) + (ws_cf.cell(40, c).value or 0) + (ws_cf.cell(18, c).value or 0)) for c in is_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_c(ws_cf.cell(19, c).value) for c in is_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_c(ws_cf.cell(21, c).value) for c in is_cols],
        ["Cash from Investing (CFI)"] + [fmt_c(ws_cf.cell(23, c).value) for c in is_cols],
        ["Dividends Paid"] + [fmt_c(ws_cf.cell(25, c).value) for c in is_cols],
        ["Net Debt Issuance / (Repayment)"] + [fmt_c((ws_cf.cell(26, c).value or 0) + (ws_cf.cell(27, c).value or 0)) for c in is_cols],
        ["Share Repurchases"] + [fmt_c(ws_cf.cell(28, c).value) for c in is_cols],
        ["Cash from Financing (CFF)"] + [fmt_c(ws_cf.cell(30, c).value) for c in is_cols],
        ["Ending Cash & Equivalents"] + [fmt_c(ws_cf.cell(34, c).value) for c in is_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_c(ws_cf.cell(37, c).value) for c in is_cols],
        ["  FCF Conversion (% of NI)"] + [fmt_p(ws_cf.cell(39, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        caption="Table A2 - Consolidated Cash Flow Statement (FY2022A–FY2030E, Base Case [ASSUMPTION])",
        source="GD SEC 10-Ks, Q3 2026 Form 10-Q, GD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab).",
        highlight_rows={4, 11, 12}, bold_rows={6, 10, 13}, font_size=6.8, left_cols={0}
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks!)
    # =========================================================================
    add_h1(doc, "Appendix B: Data Sources & References", page_break_before=True)
    add_h2(doc, "Primary SEC EDGAR Filings (CIK 0000040533)")
    sec_links = [
        ("General Dynamics Q3 2026 Form 10-Q (Period Ended Oct 4, 2026; Filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/40533/000004053326000038/gd-20261004.htm"),
        ("General Dynamics Q3 2026 Earnings Release — Form 8-K Exhibit 99.1 (Filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/40533/000004053326000036/gd-20261004exhibit991.htm"),
        ("General Dynamics Form 8-K — CEO Transition to Danny Deep (Item 5.02, Filed 2026-10-08)", "https://www.sec.gov/Archives/edgar/data/40533/000119312526417188/d122892d8k.htm"),
        ("General Dynamics Q2 2026 Form 10-Q (Period Ended Jul 5, 2026; Filed 2026-07-29)", "https://www.sec.gov/Archives/edgar/data/40533/000004053326000032/gd-20260705.htm"),
        ("General Dynamics Q1 2026 Form 10-Q (Period Ended Apr 5, 2026; Filed 2026-04-29)", "https://www.sec.gov/Archives/edgar/data/40533/000004053326000012/gd-20260405.htm"),
        ("General Dynamics 2026 Definitive Proxy Statement — DEF 14A (Filed 2026-03-27)", "https://www.sec.gov/Archives/edgar/data/40533/000130817926000168/gd014595-def14a.htm"),
        ("General Dynamics FY2025 Form 10-K (Year Ended Dec 31, 2025; Filed 2026-01-30)", "https://www.sec.gov/Archives/edgar/data/40533/000004053326000006/gd-20251231.htm"),
        ("General Dynamics FY2023 Form 10-K (FY2021–FY2022 Historicals; Filed 2024-02-08)", "https://www.sec.gov/Archives/edgar/data/40533/000004053324000007/gd-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000040533)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000040533.json"),
    ]
    for title, url in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)

    add_h2(doc, "Earnings Calls, Regulatory & Market Data Sources")
    other_links = [
        ("White House Executive Order 14372 — Prioritizing the Warfighter in Defense Contracting (Jan 7, 2026, 91 Fed. Reg. 1377)", "https://www.federalregister.gov/documents/2026/01/13/2026-00554/prioritizing-the-warfighter-in-defense-contracting"),
        ("General Dynamics Investor Relations & Financial Releases", "https://investorrelations.gd.com/"),
        ("Yahoo Finance Market Data (GD, LMT, NOC, RTX, HII, LHX, LDOS, TXT, BBD-B.TO, ^TNX, ^GSPC as of 2026-11-27 Close)", "https://finance.yahoo.com/quote/GD"),
    ]
    for title, url in other_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_bullet_p(doc, "General Dynamics Q3 2026 Earnings Conference Call Transcript (October 30, 2026 — Phebe Novakovic, Danny Deep, Kimberly Kuryea; third-party transcript archive).")
    add_bullet_p(doc, "Internal Draft Financial & Valuation Workbook: research/companies/GD/models/GD_Financial_Model_2026-11-30.xlsx (audited via LibreOffice recalculation & validate_dcf.py).")

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(disc_tbl, border_color=NAVY_HEX)
    dc = disc_tbl.cell(0, 0)
    shade_cell(dc, GREY_HEX)
    set_cell_margins(dc, top=80, bottom=80, left=100, right=100)

    disclaimers = [
        ("DRAFT STATUS NOTICE: ", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must NOT be distributed externally, published, or relied upon for trading decisions without full human analyst verification."),
        ("NOT INVESTMENT ADVICE: ", "This draft report is provided solely for internal informational and analytical review purposes. Nothing herein constitutes personalized investment advice, a solicitation, or an offer to buy, sell, or hold any security, financial instrument, or derivative. Past performance is not indicative of future results."),
        ("DATA PROVENANCE, ASSUMPTIONS & GAAP/NON-GAAP SEPARATION: ", "All historical financial metrics are extracted from General Dynamics Corporation's primary SEC EDGAR filings (FY2023 Form 10-K, FY2025 Form 10-K, Q1–Q3 2026 Form 10-Qs, 2026 DEF 14A, and Form 8-K filings) and market feeds as of November 27, 2026. All forward projections, margin trajectories, TAM estimates, WACC inputs, and valuation multiples represent illustrative draft analyst assumptions tagged [ASSUMPTION] and are subject to material change. Any unverified figure is explicitly tagged [UNSOURCED]. Stock-Based Compensation is kept strictly expensed in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow."),
        ("STANDARDIZED RATING METHODOLOGY: ", "Ratings follow an objective 12-month expected price return scale: BUY (>= +15.0% implied price upside), HOLD (-10.0% to +15.0%), and SELL (<= -10.0%). General Dynamics' $377 12-month Price Target implies +3.8% price upside (+5.5% total return including $6.36/sh dividend), corresponding to HOLD."),
    ]
    for idx_d, (hdr_txt, body_txt) in enumerate(disclaimers):
        p = dc.paragraphs[0] if idx_d == 0 else dc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.line_spacing = 1.12
        rh = p.add_run(hdr_txt); rh.bold = True; rh.font.name = "Calibri"; rh.font.size = Pt(8.5); rh.font.color.rgb = NAVY_RGB
        rb = p.add_run(body_txt); rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = DARK_RGB

    add_styled_table(
        doc,
        ["Role", "Name / Identifier", "Review Status", "Date"],
        [
            ["Primary Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING HUMAN REVIEW", "2026-11-30"],
            ["Supervisory Analyst (SA)", "[SUPERVISORY REVIEW — PENDING]", "UNAPPROVED DRAFT", "2026-11-30"],
        ],
        caption="Internal Analyst Sign-Off Block",
        font_size=8.3, left_cols={0, 1, 2}
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
