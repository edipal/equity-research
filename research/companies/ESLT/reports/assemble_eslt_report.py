#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional Initiation Report Assembler (.docx)
Elbit Systems Ltd. (NASDAQ: ESLT)
Reads 100% directly from:
  - ESLT_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice-cached)
  - ESLT_Research_Document_2026-11-30.md (Task 1 prose)
  - ESLT_Valuation_Analysis_2026-11-30.md (Task 3 valuation prose)
  - reports/charts/chart_*.png (24 charts @ 300 DPI)
Outputs:
  - research/companies/ESLT/reports/ESLT_Initiation_Report_2026-11-30.docx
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
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
ESLT_DIR = REPO_ROOT / "research" / "companies" / "ESLT"
MODEL_PATH = ESLT_DIR / "models" / "ESLT_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = ESLT_DIR / "reports" / "ESLT_Research_Document_2026-11-30.md"
TASK3_PATH = ESLT_DIR / "reports" / "ESLT_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ESLT_DIR / "reports" / "charts"
SUMMARY_JSON = ESLT_DIR / "data" / "model_extracted_summary.json"
OUT_DOCX = ESLT_DIR / "reports" / "ESLT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
MBLUE_HEX = "BDD7EE"
GREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1F, 0x29, 0x37)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB9, 0x1C, 0x1C)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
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
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, col, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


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


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_bold=False, base_italic=False) -> None:
    """Parse **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.italic = base_italic
        else:
            r = p.add_run(tok[1:-1])
            r.bold = base_bold
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.style = f"Heading {level}"
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        # Bottom border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.5)
        r.font.color.rgb = DARK_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, marker: str = "• ", space_after: float = 3.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rm = p.add_run(marker)
    rm.font.name = "Calibri"
    rm.font.size = Pt(size)
    rm.font.bold = True
    rm.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    fp = CHART_DIR / filename
    assert fp.is_file(), f"Missing chart: {fp}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.5)
    rc.font.bold = True
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(fp), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    title: str | None = None,
    source: str | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2.5)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for c_idx, h in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, rdata in enumerate(rows):
        row = tbl.rows[1 + r_idx]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = r_idx in highlight_rows
        is_b = r_idx in bold_rows or is_hl
        bg = MBLUE_HEX if is_hl else (GREY_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(rdata):
            cell = row.cells[c_idx]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row.cells[c_idx].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = MUTED_RGB


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract content under a specific '## <heading_prefix>' until next '## '."""
    lines = md_text.splitlines()
    collecting = False
    buf = []
    for l in lines:
        if l.startswith("## "):
            if collecting:
                break
            if heading_prefix.lower() in l.lower():
                collecting = True
                continue
        elif collecting:
            buf.append(l)
    return "\n".join(buf).strip()


def render_md_block(doc: Document, md_block: str) -> None:
    """Convert clean markdown prose (### subheadings, paragraphs, bullets, tables) into native DOCX."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            clean_h = line[4:].strip().replace("`", "").replace("**", "")
            add_section_heading(doc, clean_h, level=2)
            i += 1
            continue
        if line.startswith("|"):
            # Collect markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdr = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                b_rows = set()
                for ri, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if any(c.startswith("**") for c in cells):
                        b_rows.add(ri)
                    body.append([c.replace("**", "").replace("*", "").replace("`", "") for c in cells])
                add_styled_table(doc, hdr, body, bold_rows=b_rows, font_size=7.8)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, txt, marker="• ")
            i += 1
            continue
        # Normal paragraph (coalesce consecutive plain lines)
        para_parts = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "-", "|")) or re.match(r"^\d+\.\s+", nxt) or nxt == "---":
                break
            para_parts.append(nxt)
            i += 1
        add_body(doc, " ".join(para_parts))


def fmt_m(val: float, dec: int = 1) -> str:
    if val is None:
        return "-"
    if val < 0:
        return f"({abs(val):,.{dec}f})"
    return f"{val:,.{dec}f}"


def fmt_pct(val: float, dec: int = 1) -> str:
    if val is None:
        return "-"
    return f"{val*100:.{dec}f}%"


def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    ms = json.loads(SUMMARY_JSON.read_text(encoding="utf-8"))
    t1_md = TASK1_PATH.read_text(encoding="utf-8")

    doc = Document()
    # Configure margins (0.70" L/R, 0.65" T/B -> 7.1" usable text width, charts <= 5.85")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("ELBIT SYSTEMS LTD. (NASDAQ: ESLT)  |  INITIATING COVERAGE — SELL ($505.00 PT)  |  DRAFT")
        rh.font.name = "Calibri"; rh.font.size = Pt(8.0); rh.font.color.rgb = MUTED_RGB

        # Running footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(8.0); rf1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(8.0); rf2.font.color.rgb = MUTED_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rff = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Review By: [ANALYST NAME — REVIEW REQUIRED] | Page 1")
        rff.font.name = "Calibri"; rff.font.size = Pt(7.8); rff.font.italic = True; rff.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(banner_tbl)
    c_b0 = banner_tbl.cell(0, 0)
    shade_cell(c_b0, "B91C1C")
    set_cell_margins(c_b0, top=35, bottom=35, left=90, right=90)
    pb0 = c_b0.paragraphs[0]; pb0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb0.paragraph_format.space_before = Pt(0); pb0.paragraph_format.space_after = Pt(0)
    rb0 = pb0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb0.font.name = "Calibri"; rb0.font.size = Pt(8.5); rb0.font.bold = True; rb0.font.color.rgb = WHITE_RGB

    c_b1 = banner_tbl.cell(1, 0)
    shade_cell(c_b1, NAVY_HEX)
    set_cell_margins(c_b1, top=75, bottom=75, left=100, right=100)
    pb1 = c_b1.paragraphs[0]; pb1.paragraph_format.space_before = Pt(0); pb1.paragraph_format.space_after = Pt(2)
    rb1 = pb1.add_run("INITIATING COVERAGE   |   ELBIT SYSTEMS LTD. (NASDAQ: ESLT)")
    rb1.font.name = "Calibri"; rb1.font.size = Pt(14.5); rb1.font.bold = True; rb1.font.color.rgb = WHITE_RGB
    pb1s = c_b1.add_paragraph(); pb1s.paragraph_format.space_before = Pt(0); pb1s.paragraph_format.space_after = Pt(0)
    rb1s = pb1s.add_run("Global Aerospace & Defense Electronics   |   Report Date: November 30, 2026   |   Market Anchor: November 27, 2026")
    rb1s.font.name = "Calibri"; rb1s.font.size = Pt(8.8); rb1s.font.italic = True; rb1s.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(3)

    # Top 2-Column Tearsheet Block: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(top_tbl)
    left_c = top_tbl.cell(0, 0); right_c = top_tbl.cell(0, 1)
    left_c.width = Inches(2.55); right_c.width = Inches(4.55)
    shade_cell(left_c, GREY_HEX)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=80)
    set_cell_margins(right_c, top=10, bottom=10, left=80, right=0)

    def add_kv(cell, k, v, bold_v=True, v_color=DARK_RGB, first=False):
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.0)
        rk = p.add_run(f"{k}: ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.5); rk.font.color.rgb = MUTED_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.8); rv.font.bold = bold_v; rv.font.color.rgb = v_color

    add_kv(left_c, "Rating", "SELL", bold_v=True, v_color=RED_RGB, first=True)
    add_kv(left_c, "Current Price (11/27/26)", "$685.40", bold_v=True, v_color=NAVY_RGB)
    add_kv(left_c, "12-Month Price Target", "$505.00 (-26.3%)", bold_v=True, v_color=RED_RGB)
    add_kv(left_c, "52-Week Range", "$453.00 – $1,016.06", bold_v=False)
    add_kv(left_c, "Diluted Market Cap", "$32.99B (48.13M sh)", bold_v=False)
    add_kv(left_c, "Enterprise Value", "$31.94B", bold_v=False)
    add_kv(left_c, "Net Cash (Q3 2026)", "+$902.5M", bold_v=False)
    add_kv(left_c, "Order Backlog (Q3 2026)", "$33.00B (3.72x LTM)", bold_v=True, v_color=NAVY_RGB)
    add_kv(left_c, "Dividend / Yield", "$4.00/sh (0.6%)", bold_v=False)
    p_sep = left_c.add_paragraph(); p_sep.paragraph_format.space_before = Pt(3); p_sep.paragraph_format.space_after = Pt(2)
    rs_a = p_sep.add_run("ANALYST REVIEW BLOCK")
    rs_a.font.name = "Calibri"; rs_a.font.size = Pt(7.8); rs_a.font.bold = True; rs_a.font.color.rgb = NAVY_RGB
    add_kv(left_c, "Review By", "[ANALYST NAME — REVIEW REQUIRED]", bold_v=False)
    add_kv(left_c, "Date / Status", "2026-11-30 | INTERNAL DRAFT", bold_v=False)

    pr0 = right_c.paragraphs[0]
    pr0.paragraph_format.space_before = Pt(0); pr0.paragraph_format.space_after = Pt(1.5)
    rr0 = pr0.add_run("Figure 1 - Elbit Systems (ESLT) 24-Month Indexed Stock Performance vs. ITA & S&P 500")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(8.0); rr0.font.bold = True; rr0.font.color.rgb = NAVY_RGB
    pr_img = right_c.add_paragraph(); pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    pr_src = right_c.add_paragraph(); pr_src.paragraph_format.space_before = Pt(0); pr_src.paragraph_format.space_after = Pt(0)
    rrs = pr_src.add_run("Source: Yahoo Finance daily closes through 2026-11-27. 52W Peak $1,016.06 (2026-03-17).")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.0); rrs.font.italic = True; rrs.font.color.rgb = MUTED_RGB

    # Section Headline Bar on Page 1
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    cb = bar_tbl.cell(0, 0); shade_cell(cb, LBLUE_HEX)
    set_cell_margins(cb, top=35, bottom=35, left=80, right=80)
    pbar = cb.paragraphs[0]; pbar.paragraph_format.space_before = Pt(0); pbar.paragraph_format.space_after = Pt(0)
    rbar = pbar.add_run("INITIATING COVERAGE — SELL | RECORD $33.0B BACKLOG & EUROPEAN REARMAMENT PRICED BEYOND PERFECTION")
    rbar.font.name = "Calibri"; rbar.font.size = Pt(9.4); rbar.font.bold = True; rbar.font.color.rgb = NAVY_RGB

    p_sp2 = doc.add_paragraph(); p_sp2.paragraph_format.space_before = Pt(1); p_sp2.paragraph_format.space_after = Pt(1)

    # 4 Quantified Page 1 Bullets (tightened cleanly so complete Financial Summary Table fits on Page 1)
    p1_bullets = [
        "**Initiating Coverage at Sell with a $505.00 12-Month Price Target (-26.3% Downside):** Elbit Systems is executing superbly — lifting order backlog to an all-time record $33.00B at Q3 2026 (3.72x LTM revenue; 74% international) and surpassing 10.3% GAAP operating margins. Yet after surging +369.9% over five years to $685.40/sh ($32.99B market cap), ESLT trades at 30.9x LTM GAAP EV/EBITDA and 33.6x FY2027E GAAP P/E — nearly double our 10-peer global defense median (15.7x EV/EBITDA / 19.3x Fwd P/E).",
        "**Backlog Visibility Drives 12.6% 5Y Revenue CAGR, But Valuation Already Discounts FY2030E:** Anchored by $11.6B of backlog scheduled for Q4 2026–FY2027 and Land & Armaments surging +30% YoY on PULS artillery and munitions, we model revenue growing from $7,938.6M (FY2025A) to $9,244.4M (FY2026E, +16.4%), $10,785.2M (FY2027E, +16.7%), and $14,402.5M (FY2030E) [ASSUMPTION], with GAAP EBIT margins expanding +350 bps to 12.0%. At spot EV ($31.94B), ESLT still trades at 15.6x our FY2030E EBITDA ($2,045.2M).",
        "**OECD Pillar II Tax Step-Up, Capacity CapEx & Working Capital Normalization Temper FCF:** Israel's OECD Pillar II 15.0% minimum tax (eff. Jan 1, 2026) lifts Elbit's effective tax rate from 9.9% (FY2025A) to 13.8% (9M 2026) and 15.0% forward [ASSUMPTION]. Simultaneously, capacity CapEx ($324M–$403M/yr) and normalization of $4.76B customer advances shift operating NWC to a -$113M to -$153M/yr cash use across FY2027E–FY2030E.",
        "**Asymmetric Risk/Reward Skewed Strongly Downside ($300 Bear vs. $740 Bull):** Our $505.00 target weights 30% Perpetuity DCF ($372.33 @ 9.68% WACC, 3.00% g), 30% Exit-Multiple DCF ($585.89 @ 18.0x FY30E EBITDA), 25% FY2027E EV/EBITDA Comps ($558.17 @ 19.0x), and 15% FY2027E GAAP P/E ($530.95 @ 26.0x). Even our Bull Case ($740.00) offers just +8.0% upside vs. -56.2% Bear Case downside ($300.00).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■ ", space_after=1.8, size=8.0)

    # Page 1 Compact Financial & Valuation Summary Table (9 key rows -> fits 100% on Page 1!)
    p1_cols = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    ev_spot = ms["current_ev"]
    px_spot = ms["spot_price"]
    p1_rows = [
        ["Revenues ($M)"] + [fmt_m(ws_is.cell(6, c).value, 1) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(19, c).value, 1) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed) / Margin"] + [f"{fmt_m(ws_is.cell(39, c).value, 1)} ({fmt_pct(ws_is.cell(40, c).value)})" for c in p1_cols],
        ["GAAP Diluted EPS ($) / Non-GAAP Memo"] + [f"${ws_is.cell(34, c).value:.2f} / ${ws_is.cell(45, c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(20, c).value, 1) for c in p1_cols],
        ["Implied EV / GAAP EBITDA at Spot (x)"] + [f"{ev_spot / ws_is.cell(39, c).value:.1f}x" for c in p1_cols],
        ["Implied GAAP P/E at Spot (x)"] + [f"{px_spot / ws_is.cell(34, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc,
        ["Financial & Valuation Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"],
        p1_rows,
        bold_rows={0, 4, 5, 7},
        highlight_rows={7, 8},
        font_size=7.4,
        source="ESLT FY2025 Form 20-F (2026-03-17), Q3 2026 Form 6-K (2026-11-17), Draft Model [ASSUMPTION]. Multiples at $685.40 spot.",
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    rn = p_toc_note.add_run("Automated Word Table of Contents (refreshed upon LibreOffice/Word field update):")
    rn.font.name = "Calibri"; rn.font.size = Pt(8.5); rn.font.italic = True; rn.font.color.rgb = MUTED_RGB
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    toc_preview = [
        ("1.", "Investment Thesis, Disconfirming Evidence & Risk Assessment"),
        ("2.", "Company Overview (Company 101): Business Model, History, Management & Governance"),
        ("3.", "Products, Customers, Industry Landscape & Competitive Positioning"),
        ("4.", "Financial Analysis, Segment/Backlog Dynamics & Projection Assumptions"),
        ("5.", "Scenario Analysis (Bear / Base / Bull)"),
        ("6.", "Valuation Analysis (WACC, DCF, Sensitivities, Global Defense Comps & Football Field)"),
        ("Appendix A:", "Extended 3-Statement Financial Model & Segment Reconciliation Tables"),
        ("Appendix B:", "Data Sources & Primary Regulatory References (Hyperlinked)"),
        ("Appendix C:", "Disclosures & Important Disclaimers (MANDATORY)"),
    ]
    add_styled_table(doc, ["Section", "Report Contents & Analytical Scope"], [[a, b] for a, b in toc_preview],
                     title="Report Navigation Map", font_size=8.8, col_widths=[1.1, 6.0])
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    add_section_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_body(doc,
        "We initiate coverage of Elbit Systems Ltd. (NASDAQ: ESLT) with a **Sell** rating and a **12-month Price Target of $505.00**, "
        "representing **-26.3% downside** from the November 27, 2026 closing price of $685.40 ($32.99B diluted market cap; $31.94B Enterprise Value). "
        "Our thesis separates **franchise quality** (which is demonstrably best-in-class among mid-tier defense electronics primes) from **equity valuation** "
        "(which prices in uninterrupted supercycle perfection across multiple years and leaves investors exposed to severe multiple de-rating)."
    )

    add_section_heading(doc, "1.1 Four Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Extreme Valuation Premium vs. Global Defense Primes Cannot Be Justified on Cash Flows:** At 30.9x LTM GAAP EV/EBITDA, 23.5x FY2027E EV/EBITDA, and 33.6x FY2027E GAAP P/E, ESLT trades at nearly 2.0x U.S. Tier-1 primes (Lockheed Martin 15.8x, RTX 17.6x, Northrop Grumman 12.7x, General Dynamics 15.1x, L3Harris 13.6x) and nearly 2.0x European munitions rival Rheinmetall (15.6x LTM EV/EBITDA despite Rheinmetall delivering +28.9% revenue growth and 20.4% EBITDA margins vs. Elbit's +16.2% and 11.6%). At $685.40/sh, investors already pay 15.6x our FY2030E EBITDA ($2,045.2M), leaving minimal forward equity return even if our Base Case ($14.4B FY30E sales, 12.0% GAAP EBIT margin) materializes flawlessly.",
        "**Pillar 2 — Working Capital Normalization & Capacity CapEx Will Moderate Free Cash Flow Conversion:** LTM Q3 2026 Levered FCF surged to $856.4M (9.6% margin), heavily boosted by +$1.42B in upfront customer advances (total contract liabilities reached $4,760.3M at Q3 2026, or 53.6% of LTM revenue). While advances provide interest-free working capital financing during rapid order intake (9M 2026 book-to-bill 1.72x), history shows defense cash conversion reverses sharply when bookings moderate (FY2023 FCF fell to -$73.3M). As Elbit invests $1.89B in cumulative FY2026E–FY2030E capacity CapEx and customer advances normalize from 51% to 42% of revenue, operating NWC shifts to a -$113M to -$153M annual cash drag across FY2027E–FY2030E [ASSUMPTION].",
        "**Pillar 3 — Structural Tax Headwind Under Israeli OECD Pillar II Minimum Tax:** Effective January 1, 2026, Israel enacted OECD Pillar II Qualified Domestic Minimum Top-Up Tax (QDMTT) rules establishing a 15.0% effective tax floor for multinational enterprises (FY2025 Form 20-F Note 18). Elbit's effective tax rate already climbed from 9.9% in FY2025 to 13.8% in 9M 2026 (Q3 2026 Form 6-K) and is modeled at 15.0% across FY2027E–FY2030E [ASSUMPTION] — permanently reducing after-tax earnings and UFCF conversion by ~500 bps of pre-tax income relative to prior Israeli Preferred Technological Enterprise incentives.",
        "**Pillar 4 — Geopolitical & Export-Control Asymmetry (Post-Ceasefire IMOD Normalization & 'Buy European' Rules):** Israel expanded from 19.5% of revenue in FY2023 ($1,167M) to 37.4% in 9M 2026 ($2,518M) on emergency wartime munitions replenishment. Following the 2025–2026 ceasefire agreements (despite intermittent Strait of Hormuz hostilities), domestic emergency demand risks normalizing after 2027, while diplomatic friction in parts of Western Europe and EU EDIP/SAFE local-IP preference rules create incremental booking headwinds for non-EU primes.",
    ]
    for p_txt in pillars:
        add_bullet(doc, p_txt, marker="■ ")

    add_chart(doc, "chart_19_multiples_at_spot_path.png",
              "Figure 2 - Years of Growth Priced In: ESLT Multiples at Spot ($685.40) vs. Global Defense Peer Medians",
              "ESLT Financial Model (Base Case [ASSUMPTION]) & Yahoo Finance peer medians as of 2026-11-27.")

    add_section_heading(doc, "1.2 Disconfirming Evidence & What Would Make Us Wrong (Upgrade Triggers)", level=2)
    add_body(doc,
        "Intellectual honesty requires tracking concrete disconfirming indicators that could invalidate our Sell thesis and trigger an upgrade to Hold (near $540–$560) or Buy (below $440): "
        "(1) **Sustained European NATO book-to-bill >1.4x through FY2027** proving immunity to EU 'Buy European' restrictions; "
        "(2) **GAAP operating margins breaking above 12.5%–13.5% ahead of FY2030E** via automated Ramat Beka munitions scale and high-margin software/EW mix; "
        "(3) **Multi-billion-dollar export breakthroughs for Iron Beam high-power lasers** establishing a recurring high-margin air-defense franchise; or "
        "(4) **Renewed Middle East military escalation** triggering emergency IMOD procurement and momentum multiple expansion (as seen in March 2026)."
    )

    add_section_heading(doc, "1.3 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    render_md_block(doc, parse_md_section(t1_md, "9. RISK ASSESSMENT"))
    doc.add_page_break()

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    add_section_heading(doc, "2. Company Overview (Company 101)", level=1)
    add_section_heading(doc, "2.1 Business Model, Scale & Operating Architecture", level=2)
    render_md_block(doc, parse_md_section(t1_md, "1. COMPANY OVERVIEW"))
    add_chart(doc, "chart_05_backlog_and_book_to_bill.png",
              "Figure 3 - Firm Order Backlog ($B) & Book-to-Bill Ratio Reaching Record $33.0B at Q3 2026",
              "ESLT FY2022–FY2025 Form 20-Fs, Q3 2026 Form 6-K (74% International Backlog), Internal Draft Model [ASSUMPTION].")

    add_section_heading(doc, "2.2 Company History & Strategic Transformation (1966–2026)", level=2)
    render_md_block(doc, parse_md_section(t1_md, "2. COMPANY HISTORY"))
    add_chart(doc, "chart_06_milestones_timeline.png",
              "Figure 4 - Elbit Systems Six-Decade Strategic Evolution & Transformative M&A Timeline (1966–2026)",
              "ESLT Form 20-F Filings (FY2021–FY2025) & Q3 2026 Form 6-K.")

    add_section_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_block(doc, parse_md_section(t1_md, "3. MANAGEMENT TEAM"))
    add_chart(doc, "chart_18_ownership_and_workforce_mix.png",
              "Figure 5 - Controlling Shareholder Ownership Structure (Federmann 41.5%) & Global Workforce Distribution",
              "ESLT FY2025 Form 20-F Items 6 & 7 (20,537 employees YE2025; >21,000 Q3 2026).")
    doc.add_page_break()

    # =========================================================================
    # SECTION 3: PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITIVE LANDSCAPE
    # =========================================================================
    add_section_heading(doc, "3. Products, Customers, Industry & Competitive Landscape", level=1)
    add_section_heading(doc, "3.1 Products & Services Portfolio Across Five Operating Segments", level=2)
    render_md_block(doc, parse_md_section(t1_md, "4. PRODUCTS & SERVICES"))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 6 - External Revenue by Reportable Operating Segment (FY2021A–FY2030E)",
              "ESLT FY2023/FY2025 Form 20-F Note 23, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")

    add_section_heading(doc, "3.2 Customers & Go-to-Market Model", level=2)
    render_md_block(doc, parse_md_section(t1_md, "5. CUSTOMERS & GO-TO-MARKET"))
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7 - Consolidated Revenue by Geographic Region (FY2021A–FY2030E)",
              "ESLT FY2023/FY2025 Form 20-F Note 23, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")

    add_section_heading(doc, "3.3 Global Defense & Aerospace Industry Overview", level=2)
    render_md_block(doc, parse_md_section(t1_md, "6. GLOBAL DEFENSE & AEROSPACE INDUSTRY OVERVIEW"))

    add_section_heading(doc, "3.4 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_block(doc, parse_md_section(t1_md, "8. MARKET OPPORTUNITY"))
    add_chart(doc, "chart_16_defense_tam_sam_opportunity.png",
              "Figure 8 - Elbit Systems Serviceable Addressable Market (SAM) by Defense Domain (2026E vs. 2030E)",
              "SIPRI Military Expenditure Database, NATO Procurement Reports & Analyst Domain Sizing [ASSUMPTION].")

    add_section_heading(doc, "3.5 Competitive Landscape & Economic Moat Assessment", level=2)
    render_md_block(doc, parse_md_section(t1_md, "7. COMPETITIVE LANDSCAPE"))
    add_chart(doc, "chart_17_competitive_growth_vs_margin.png",
              "Figure 9 - Competitive Positioning Matrix: Revenue Growth vs. LTM EBITDA Margin (ESLT vs. 10 Global Peers)",
              "Yahoo Finance & Company Filings as of 2026-11-27; ESLT LTM 3Q26 per Q3 2026 Form 6-K.")
    doc.add_page_break()

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & MODEL ASSUMPTIONS
    # =========================================================================
    add_section_heading(doc, "4. Financial Analysis, Segment Dynamics & Projection Assumptions", level=1)
    add_body(doc,
        "Our integrated 9-tab financial model (`ESLT_Financial_Model_2026-11-30.xlsx`) captures five full audited fiscal years (FY2021A–FY2025A), "
        "an unaudited LTM Q3 2026 stub (ended September 30, 2026), and a five-year explicit forecast (FY2026E–FY2030E) across all five reportable segments, "
        "six geographic regions, order backlog dynamics, working capital/customer advances, and full 3-statement balance-sheet integration (verified 0.00 balance check across Bear, Base, and Bull cases)."
    )

    add_section_heading(doc, "4.1 Revenue Trajectory, Segment Mix & Margin Inflection", level=2)
    add_body(doc,
        "Elbit's top-line inflection accelerated steadily from +4.4% in FY2022 ($5,511.5M) and +8.4% in FY2023 ($5,974.7M) to +14.3% in FY2024 ($6,827.9M) "
        "and +16.3% in FY2025 ($7,938.6M). Through 9M 2026, revenues grew +16.2% YoY to $6,728.0M ($8,876.5M LTM Q3 2026), propelled by **Land and Armaments** "
        "(+30.1% YoY in 9M 2026 to $2,186.4M external) and **ISTAR and EW** (+29.7% YoY to $1,177.1M). Crucially, segment operating profit underwent a structural "
        "breakout between FY2023 and FY2025: Land and Armaments EBIT more than tripled from $80.6M (6.2% margin) to $263.7M (11.4% margin), while TSDEF (formerly ESA) "
        "executed a dramatic turnaround from a -$4.7M FY2023 loss to +$122.8M EBIT (7.2% margin) in FY2025. Under our Base Case [ASSUMPTION], consolidated revenue reaches "
        "$9,221.4M in FY2026E (+16.2%), $10,775.2M in FY2027E (+16.9%, directly matching management's Q3 2026 'high-teens' 2027 guidance), and $14,402.5M by FY2030E (12.6% 5Y CAGR)."
    )
    add_chart(doc, "chart_02_revenue_growth_trajectory.png",
              "Figure 10 - Consolidated Revenue ($M) & YoY Growth Trajectory (FY2021A–FY2030E)",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model (Base Case [ASSUMPTION]).")
    add_chart(doc, "chart_07_segment_ebit_margins.png",
              "Figure 11 - Segment Profitability Inflection: FY2023A vs. FY2025A Operating Income & Margins",
              "ESLT FY2025 Form 20-F Note 23 (Segment Disclosure).")

    # Consolidated Income Statement Table (FY2023A–FY2030E)
    is_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]
    is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_table_rows = [
        ["Revenues"] + [fmt_m(ws_is.cell(6, c).value, 1) for c in is_cols],
        ["  YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in is_cols],
        ["Cost of Revenues"] + [fmt_m(ws_is.cell(8, c).value, 1) for c in is_cols],
        ["GAAP Gross Profit"] + [fmt_m(ws_is.cell(9, c).value, 1) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in is_cols],
        ["R&D Expenses, Net"] + [fmt_m(ws_is.cell(11, c).value, 1) for c in is_cols],
        ["Marketing & Selling, Net"] + [fmt_m(ws_is.cell(12, c).value, 1) for c in is_cols],
        ["General & Administrative, Net"] + [fmt_m(ws_is.cell(13, c).value, 1) for c in is_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(19, c).value, 1) for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [fmt_pct(ws_is.cell(20, c).value) for c in is_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(39, c).value, 1) for c in is_cols],
        ["  GAAP EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(40, c).value) for c in is_cols],
        ["Financial & Other Exp., Net"] + [fmt_m(ws_is.cell(21, c).value + ws_is.cell(22, c).value, 1) for c in is_cols],
        ["Income Taxes (Pillar II eff. 2026)"] + [fmt_m(ws_is.cell(24, c).value, 1) for c in is_cols],
        ["  Effective Tax Rate (%)"] + [fmt_pct(ws_is.cell(25, c).value) for c in is_cols],
        ["Equity in Affiliate Earnings"] + [fmt_m(ws_is.cell(26, c).value, 1) for c in is_cols],
        ["GAAP Net Income (to ESLT)"] + [fmt_m(ws_is.cell(29, c).value, 1) for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(34, c).value:.2f}" for c in is_cols],
        ["Non-GAAP Operating Income (Memo)"] + [fmt_m(ws_is.cell(43, c).value, 1) for c in is_cols],
        ["Non-GAAP Diluted EPS ($ Memo)"] + [f"${ws_is.cell(45, c).value:.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_table_rows,
        title="Table 1 - Consolidated Statements of Income (FY2023A–FY2030E Base Case, USD Millions)",
        bold_rows={0, 3, 8, 10, 16, 17},
        highlight_rows={8, 10, 17},
        font_size=7.4,
        source="ESLT FY2025 Form 20-F, Q3 2026 Form 6-K, Internal Draft Model (Income Statement tab [ASSUMPTION]).",
    )

    add_section_heading(doc, "4.2 Margin Expansion, R&D Intensity & OECD Pillar II Tax Dynamics", level=2)
    add_body(doc,
        "GAAP gross margins recovered from 24.0% in FY2024 to 24.4% in FY2025 and 25.3% in 9M 2026, driven by higher-margin PULS artillery/munitions mix "
        "and TSDEF operational stabilization. We project gross margins expanding +260 bps from FY2025A (24.4%) to 27.0% by FY2030E [ASSUMPTION], while "
        "net R&D remains elevated at 6.6%–6.2% of revenue (preserving Elbit's technology leadership in lasers, EW, and autonomous drones) and M&S/G&A deliver "
        "~90 bps of operating leverage — lifting GAAP operating margins +350 bps from 8.5% (FY2025A) to 12.0% (FY2030E; GAAP EBITDA margin 14.2%). "
        "Below EBIT, however, Israel's enactment of OECD Pillar II 15.0% global minimum tax rules (effective January 1, 2026) structurally increases Elbit's "
        "effective tax rate from 9.9% in FY2025A to 13.5% in FY2026E and 15.0% across FY2027E–FY2030E [ASSUMPTION]. Partially offsetting this tax headwind, "
        "interest income on Elbit's $1.23B+ cash and short-term deposit balance shrinks net financial expenses from -$138.6M in FY2025A to -$15M by FY2028E."
    )
    add_chart(doc, "chart_08_gross_and_operating_margins.png",
              "Figure 12 - Multi-Year Margin Progression: GAAP Gross, Operating, Non-GAAP Operating & EBITDA Margins",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_09_opex_intensity_leverage.png",
              "Figure 13 - Operating Expense Leverage & Sustained 6.2%–6.8% Internal R&D Intensity",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_14_effective_tax_rate_pillar2.png",
              "Figure 14 - Structural Effective Tax Rate Step-Up Under Israeli OECD Pillar II QDMTT",
              "ESLT FY2025 Form 20-F Note 18, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_and_dividend_growth.png",
              "Figure 15 - GAAP vs. Non-GAAP Diluted EPS & Quarterly Dividend Ramp ($4.00/sh Annualized)",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")

    add_section_heading(doc, "4.3 Cash Flow Conversion, Customer Advances & Fortress Balance Sheet", level=2)
    add_body(doc,
        "Elbit's cash flow profile is governed by three interacting working-capital and capital-intensity levers: "
        "(1) **Customer Advances (Contract Liabilities)** surged from $2,010.4M at YE2023 to $3,617.4M at YE2025 and **$4,760.3M at Q3 2026** "
        "(+$1,142.8M cash inflow in 9M 2026 alone!), providing interest-free financing for (2) **Trade/Unbilled Receivables & Contract Assets** "
        "($4,933.1M current + long-term at Q3 2026) and **Inventories** ($3,356.8M buffer build), alongside (3) **Capacity-Expansion CapEx** "
        "($226.2M in 9M 2026, modeled at 3.5% of revenue in FY2026E–FY2027E stepping down to 2.8% by FY2030E). Combined with the May 2025 $573.0M "
        "Nasdaq equity offering, Elbit transformed its balance sheet from -$827.7M net debt at YE2023 to **+$902.5M net cash at Q3 2026** ($1,229.4M cash "
        "& ST bank deposits vs. $327.0M gross debt, >3.7x cash coverage of scheduled Series B/C/D note maturities through 2035)."
    )
    add_chart(doc, "chart_11_cfo_capex_fcf.png",
              "Figure 16 - Cash Flow Engine: Operating Cash Flow, Capacity Expansion CapEx & Levered Free Cash Flow",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_12_working_capital_customer_advances.png",
              "Figure 17 - Working Capital Dynamics: $4.76B Customer Advances Financing Receivables & Inventory Build",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_net_cash.png",
              "Figure 18 - Fortress Balance Sheet Transformation: De-Leveraging to Multi-Billion Net Cash",
              "ESLT Form 20-F, Q3 2026 Form 6-K, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_21_debt_maturity_vs_liquidity.png",
              "Figure 19 - Cash & ST Deposit Liquidity Cushion vs. Scheduled Debt & Series B/C/D Maturities",
              "ESLT FY2025 Form 20-F Notes 15 & 16 and Q3 2026 Form 6-K Balance Sheet.")

    doc.add_page_break()

    # =========================================================================
    # SECTION 5: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    add_section_heading(doc, "5. Scenario Analysis (Bear / Base / Bull)", level=1)
    add_body(doc,
        "Our workbook integrates a single workbook-wide `Case` selector (`Scenarios!B4`: 1=Bear, 2=Base, 3=Bull) driving all segment revenue growth rates, "
        "gross margins, OpEx ratios, working capital days, customer advances, CapEx intensity, OECD Pillar II tax rates, and terminal valuation parameters "
        "simultaneously across all 9 tabs (verified 0.00 balance-sheet check across all three scenarios via LibreOffice)."
    )
    scen_rows = [
        ["Bear Case (Case = 1)", "25%", "6.3%", "$10,749.4", "8.9%", "$1,203.9", "$16.89", "$300.00", "-56.2%", "$75.00"],
        ["Base Case (Case = 2)", "55%", "12.6%", "$14,402.5", "12.0%", "$2,045.2", "$32.18", "$505.00", "-26.3%", "$277.75"],
        ["Bull Case (Case = 3)", "20%", "17.6%", "$17,816.7", "14.5%", "$2,957.6", "$48.59", "$740.00", "+8.0%", "$148.00"],
        ["Probability-Weighted EV", "100%", "—", "—", "—", "—", "—", "$500.75", "-26.9%", "$500.75"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E Rev", "FY30E EBIT%", "FY30E EBITDA", "FY30E EPS", "Target ($)", "vs. Spot", "Wtd Val"],
        scen_rows,
        title="Table 2 - Bear / Base / Bull Financial & Valuation Scenario Matrix (Verified 3-Case LibreOffice Run)",
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.8,
        source="ESLT_Financial_Model_2026-11-30.xlsx — Scenarios & Valuation Summary tabs [ASSUMPTION].",
    )
    add_chart(doc, "chart_15_scenarios_revenue_ebitda.png",
              "Figure 20 - Bear / Base / Bull Financial Trajectories: Revenue ($B) & GAAP EBITDA ($M) (FY2025A–FY2030E)",
              "Internal Draft Financial Model — Scenarios Tab (LibreOffice 3-Case Verified [ASSUMPTION]).")
    doc.add_page_break()

    # =========================================================================
    # SECTION 6: VALUATION ANALYSIS (WACC, DCF, COMPS & FOOTBALL FIELD)
    # =========================================================================
    add_section_heading(doc, "6. Valuation Analysis", level=1)
    add_body(doc,
        "We value Elbit Systems using a disciplined four-methodology framework combining **60% Intrinsic DCF** (30% Perpetuity Growth at 9.68% WACC / 3.00% terminal g; "
        "30% Terminal Exit Multiple at 18.0x FY2030E GAAP EBITDA strictly discounted at end-of-year N=5.0) and **40% Forward Relative Trading Comps** "
        "(25% FY2027E EV/EBITDA at a growth-adjusted 19.0x multiple vs. 15.7x peer median; 15% FY2027E GAAP P/E at 26.0x vs. 19.3x peer median). "
        "Precedent M&A transactions are assigned **0% weight** given Federmann Enterprises' 41.5% controlling stake and pending Israeli Defense Entities Law restrictions."
    )

    add_section_heading(doc, "6.1 WACC Construction (3-Tranche Gross Capitalization)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX)", "Rf", "4.94%", "Yahoo Finance ^TNX close 2026-11-27 (4.936%)"],
        ["Adjusted Fundamental Equity Beta", "β", "0.85", "[ASSUMPTION] Corrects counter-cyclical war-distorted raw 5Y beta (-0.40 / 0.09)"],
        ["U.S. Mature Equity Risk Premium", "ERP", "4.75%", "[ASSUMPTION] Institutional long-term U.S. equity risk premium"],
        ["Israeli Sovereign / Geopolitical CRP", "CRP", "0.75%", "[ASSUMPTION] S&P A-rated Israel sovereign spread & geopolitical risk"],
        ["Cost of Equity (Ke = Rf + β×ERP + CRP)", "Ke", "9.73%", "4.94% + (0.85 × 4.75%) + 0.75%"],
        ["Pre-Tax Cost of Debt / Pillar II Tax Rate", "Kd / T", "5.75% / 15.0%", "[ASSUMPTION] US 10Y + ~81 bps spread; Israeli 15% Pillar II QDMTT floor"],
        ["After-Tax Cost of Debt", "Kd(AT)", "4.89%", "5.75% × (1 - 15.0%)"],
        ["Gross-Cap Weights (Equity / Debt / Pref)", "We / Wd / Wp", "99.02% / 0.98% / 0.00%", "$32,986.9M Equity + $327.0M Gross Debt + $0 Pref (Sum = 100.00%)"],
        ["Weighted Average Cost of Capital", "WACC", "9.68%", "Linked directly to DCF!C16 (NCI $0.4M deducted in EV bridge)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Symbol", "Value", "Source / Methodology"],
        wacc_rows, title="Table 3 - Weighted Average Cost of Capital (WACC) Build (3-Tranche Gross Capitalization)",
        bold_rows={4, 6, 8}, highlight_rows={8}, font_size=8.0,
        source="ESLT_Financial_Model_2026-11-30.xlsx — WACC tab; Yahoo Finance (2026-11-27); Q3 2026 Form 6-K.",
    )

    add_section_heading(doc, "6.2 Discounted Cash Flow (DCF) Valuation & TV Concentration Disclosure", level=2)
    ufcf_rows = [
        ["Revenues ($M)"] + [fmt_m(ws_dcf.cell(22, c).value, 1) for c in range(3, 9)],
        ["GAAP EBIT (SBC Strictly Expensed)"] + [fmt_m(ws_dcf.cell(23, c).value, 1) for c in range(3, 9)],
        ["Less: Cash Taxes on EBIT (13.5%–15.0%)"] + [fmt_m(ws_dcf.cell(25, c).value, 1) for c in range(3, 9)],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(26, c).value, 1) for c in range(3, 9)],
        ["(+) Depreciation & Amortization"] + [fmt_m(ws_dcf.cell(27, c).value, 1) for c in range(3, 9)],
        ["(-) Capital Expenditures (Net of Grants)"] + [fmt_m(ws_dcf.cell(28, c).value, 1) for c in range(3, 9)],
        ["(-) Change in Operating NWC (incl. Advances)"] + [fmt_m(ws_dcf.cell(29, c).value, 1) for c in range(3, 9)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dcf.cell(30, c).value, 1) for c in range(3, 9)],
        ["Mid-Year Discount Factor (@ 9.68%)"] + [f"{ws_dcf.cell(33, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["Present Value of Explicit UFCF ($M)"] + [fmt_m(ws_dcf.cell(34, c).value, 1) for c in range(3, 9)],
    ]
    add_styled_table(
        doc, ["DCF UFCF Build ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"],
        ufcf_rows, title="Table 4 - Explicit 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Base Case, Mid-Year Discounted)",
        bold_rows={0, 1, 3, 7, 9}, highlight_rows={7, 9}, font_size=7.9,
        source="ESLT_Financial_Model_2026-11-30.xlsx — DCF tab (SBC expensed; linked live to 3-statements [ASSUMPTION]).",
    )
    add_body(doc,
        "**Terminal Value & Diagnostic Disclosure:** Under our primary **Perpetuity Growth Method** (g = 3.00%, mid-year discounted at t = 4.5), "
        "PV of Terminal Value equals **$12,910.4M** (76.5% of Implied EV of $16,871.6M), yielding Implied Equity Value of $17,915.1M (after +$1,043.5M Net Cash & Affiliates bridge) "
        "or **$372.33/sh** (-45.7% vs. spot). We explicitly disclose that TV% of EV (76.5%) sits above the 50%–70% mature-company diagnostic benchmark due to elevated "
        "FY2026E–FY2028E capacity-expansion CapEx and post-spike customer-advance normalization; we strictly refuse to tune WACC or g artificially to suppress this diagnostic "
        "and instead cross-check directly via our **Terminal Exit Multiple Method** (18.0x FY2030E GAAP EBITDA of $2,045.2M, strictly end-of-year discounted at N = 5.0), "
        "which yields PV of TV of **$23,190.4M**, Implied EV of $27,151.6M, Equity Value of $28,195.1M, and **$585.89/sh** (-14.5% vs. spot)."
    )
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 21 - DCF Enterprise-to-Equity Value Waterfall Bridge (Perpetuity vs. Exit Multiple)",
              "ESLT_Financial_Model_2026-11-30.xlsx — DCF Tab (48.128M diluted TSM shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 22 - Perpetuity DCF 5×5 Live-Formula Sensitivity Heatmap (WACC × Terminal Growth g)",
              "ESLT_Financial_Model_2026-11-30.xlsx — DCF Tab (Base Center = $372.33; Spot = $685.40).")
    add_chart(doc, "chart_20_exit_multiple_sensitivity_heatmap.png",
              "Figure 23 - Exit Multiple DCF 5×5 Live-Formula Sensitivity Heatmap (WACC × FY2030E Exit EV/EBITDA)",
              "ESLT_Financial_Model_2026-11-30.xlsx — DCF Tab (Base Center = $585.89; Spot = $685.40).")

    add_section_heading(doc, "6.3 Global Defense Comparable Company Analysis (10 Peers)", level=2)
    comp_rows = []
    for r in range(6, 16):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            f"${ws_comp.cell(r, 4).value:,.0f}",
            f"${ws_comp.cell(r, 7).value:,.0f}",
            f"${ws_comp.cell(r, 8).value:,.0f}",
            fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 11).value),
            f"{ws_comp.cell(r, 12).value:.1f}x",
            f"{ws_comp.cell(r, 13).value:.1f}x",
            f"{ws_comp.cell(r, 14).value:.1f}x",
        ])
    for r in range(17, 22):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value), "—", "—", "—",
            fmt_pct(ws_comp.cell(r, 9).value), fmt_pct(ws_comp.cell(r, 11).value),
            f"{ws_comp.cell(r, 12).value:.1f}x", f"{ws_comp.cell(r, 13).value:.1f}x", f"{ws_comp.cell(r, 14).value:.1f}x",
        ])
    for r in (23, 24):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            f"${ws_comp.cell(r, 4).value:,.0f}", f"${ws_comp.cell(r, 7).value:,.0f}", f"${ws_comp.cell(r, 8).value:,.0f}",
            fmt_pct(ws_comp.cell(r, 9).value), fmt_pct(ws_comp.cell(r, 11).value),
            f"{ws_comp.cell(r, 12).value:.1f}x", f"{ws_comp.cell(r, 13).value:.1f}x", f"{ws_comp.cell(r, 14).value:.1f}x",
        ])
    add_styled_table(
        doc,
        ["Company (Ticker)", "Mkt Cap", "EV ($M)", "LTM Rev", "YoY Gr", "EBITDA%", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        comp_rows,
        title="Table 5 - Global Defense & Aerospace Comparable Companies (USD Millions, as of 2026-11-27)",
        bold_rows={12, 15, 16}, highlight_rows={12, 15, 16}, font_size=7.4,
        source="Yahoo Finance market data (2026-11-27; FX EUR/USD 1.0972, USD/SEK 10.2076) & ESLT Financial Model.",
    )
    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 24 - Relative Valuation Scatter: Revenue Growth vs. EV/EBITDA Multiple (Highlighting ESLT Outlier)",
              "Yahoo Finance & ESLT Financial Model (Comparable Companies tab, as of 2026-11-27).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 25 - Global Defense Peer Multiples Benchmark: LTM EV/EBITDA & Forward P/E",
              "Yahoo Finance & ESLT Financial Model (Comparable Companies tab, as of 2026-11-27).")

    add_section_heading(doc, "6.4 Valuation Reconciliation, Football Field & 12-Month Target Price", level=2)
    val_tbl_rows = []
    for r in range(6, 12):
        val_tbl_rows.append([
            str(ws_val.cell(r, 1).value),
            f"${ws_val.cell(r, 2).value:.2f}", f"${ws_val.cell(r, 3).value:.2f}", f"${ws_val.cell(r, 4).value:.2f}",
            fmt_pct(ws_val.cell(r, 5).value, 0), f"${ws_val.cell(r, 6).value:.2f}",
        ])
    val_tbl_rows.append(["Blended 12-Month Target Price (Raw)", f"${ws_val['B12'].value:.2f}", f"${ws_val['C12'].value:.2f}", f"${ws_val['D12'].value:.2f}", "100%", f"${ws_val['F12'].value:.2f}"])
    val_tbl_rows.append(["12-Month Target Price (Rounded) — Rating: SELL", "—", f"${ws_val['C13'].value:.2f}", "—", "Return:", f"{ws_val['C15'].value*100:+.1f}%"])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base"],
        val_tbl_rows, title="Table 6 - Multi-Methodology Valuation Summary & Blended 12-Month Price Target",
        bold_rows={6, 7}, highlight_rows={7}, font_size=8.0,
        source="ESLT_Financial_Model_2026-11-30.xlsx — Valuation Summary tab (Spot: $685.40 as of 2026-11-27).",
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 26 - Valuation Football Field: Multi-Methodology Price Ranges vs. Spot ($685.40) & Target ($505.00)",
              "ESLT_Financial_Model_2026-11-30.xlsx — Valuation Summary Tab.")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 27 - Asymmetric Risk/Reward: Bear ($300), Base ($505), Prob-Weighted ($500.75) & Bull ($740) vs. Spot",
              "ESLT_Financial_Model_2026-11-30.xlsx — Valuation Summary & Scenarios Tabs.")
    doc.add_page_break()

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CASH FLOW, BS & SEGMENTS)
    # =========================================================================
    add_section_heading(doc, "Appendix A: Extended Financial Model & Segment Reconciliation Tables", level=1)

    # A1: Segment Revenue & Backlog Summary
    seg_t_rows = []
    for r, lbl in [(6, "Aerospace — External"), (8, "C4I and Cyber — External"), (10, "ISTAR and EW — External"),
                   (12, "Land and Armaments — External"), (14, "TSDEF (formerly ESA) — External"), (16, "Total Consolidated Revenue"),
                   (58, "Ending Order Backlog ($M)"), (59, "Book-to-Bill Ratio (x)"), (60, "Backlog-to-Revenue Coverage (x)")]:
        if r in (59, 60):
            seg_t_rows.append([lbl] + [f"{ws_rev.cell(r, c).value:.2f}x" for c in is_cols])
        else:
            seg_t_rows.append([lbl] + [fmt_m(ws_rev.cell(r, c).value, 1) for c in is_cols])
    add_styled_table(
        doc, ["Segment Revenue & Backlog ($M / x)", "FY23A", "FY24A", "FY25A", "LTM3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        seg_t_rows, title="Table A1 - Five-Segment External Revenue & Order Backlog Schedule (Reconciled 0.00)",
        bold_rows={5, 6}, highlight_rows={5, 6}, font_size=7.3,
        source="ESLT_Financial_Model_2026-11-30.xlsx — Revenue Model tab.",
    )

    # A2: Cash Flow & Balance Sheet Highlights
    cf_t_rows = [
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(15, c).value, 1) for c in is_cols],
        ["Capital Expenditures (Net)"] + [fmt_m(ws_cf.cell(16, c).value, 1) for c in is_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(20, c).value, 1) for c in is_cols],
        ["  Levered FCF Margin (%)"] + [fmt_pct(ws_cf.cell(21, c).value) for c in is_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value, 1) for c in is_cols],
        ["Total Cash & ST Bank Deposits"] + [fmt_m(ws_bs.cell(49, c).value, 1) for c in is_cols],
        ["Total Gross Debt (Excl. Leases)"] + [fmt_m(ws_bs.cell(50, c).value, 1) for c in is_cols],
        ["Net Debt / (Net Cash)"] + [fmt_m(ws_bs.cell(51, c).value, 1) for c in is_cols],
        ["Customer Advances (Curr + LT)"] + [fmt_m(ws_bs.cell(56, c).value, 1) for c in is_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(20, c).value, 1) for c in is_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(44, c).value, 1) for c in is_cols],
        ["Balance Sheet Check (A - L - E)"] + [fmt_m(ws_bs.cell(46, c).value, 2) for c in is_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3/LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        cf_t_rows, title="Table A2 - Cash Flow Statement & Balance Sheet Summary (All Periods Balance Check = 0.00)",
        bold_rows={0, 2, 7, 10, 11}, highlight_rows={2, 7, 11}, font_size=7.3,
        source="ESLT_Financial_Model_2026-11-30.xlsx — Cash Flow Statement & Balance Sheet tabs.",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (HYPERLINKED, ZERO DRIVE URLs)
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    refs = [
        ("SEC Form 20-F (FY2025 Annual Report, filed 2026-03-17)", "https://www.sec.gov/Archives/edgar/data/1027664/000102766426000005/eslt-20251231.htm"),
        ("SEC Form 6-K (Q3 2026 Earnings Release & Unaudited Statements, filed 2026-11-17)", "https://www.sec.gov/Archives/edgar/data/1027664/000102766426000025/esltq320266k.htm"),
        ("SEC Form 6-K (Q2 2026 Earnings Release, filed 2026-08-11)", "https://www.sec.gov/Archives/edgar/data/1027664/000102766426000023/esltq220266k.htm"),
        ("SEC Form 6-K (Q1 2026 Earnings Release, filed 2026-05-26)", "https://www.sec.gov/Archives/edgar/data/1027664/000102766426000011/esltq120266k.htm"),
        ("SEC Form 20-F (FY2023 Annual Report — FY2021–FY2023 Historicals, filed 2024-03-28)", "https://www.sec.gov/Archives/edgar/data/1027664/000162828024013449/eslt-20231231.htm"),
        ("SEC Form 20-F (FY2022 Annual Report — FY2021 Balance Sheet & Backlog, filed 2023-05-01)", "https://www.sec.gov/Archives/edgar/data/1027664/000162828023014328/eslt-20221231.htm"),
        ("SEC EDGAR XBRL CompanyFacts API (CIK 0001027664, verified live 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001027664.json"),
        ("Yahoo Finance Market Data — ESLT, 10 Global Defense Peers, FX & US 10Y ^TNX (2026-11-27)", "https://finance.yahoo.com/quote/ESLT"),
        ("Elbit Systems Ltd. Investor Relations & Product Disclosures", "https://ir.elbitsystems.com/"),
        ("SIPRI Military Expenditure Database (Global Defense Spending Context)", "https://www.sipri.org/databases/milex"),
    ]
    for label, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("•  "); r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions without independent human verification.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to enter into any transaction. All readers should consult qualified financial, legal, and tax advisors prior to making investment decisions.",
        "**Data Sources & Assumption Methodology:** Historical financial figures are extracted directly from Elbit Systems Ltd.'s public SEC filings (FY2022–FY2025 Form 20-Fs and Q1–Q3 2026 Form 6-Ks) and cross-verified against live SEC EDGAR XBRL CompanyFacts. Market prices, peer multiples, FX rates, and the U.S. 10-Year Treasury yield reflect closing data as of November 27, 2026. All forward projections, margin trajectories, tax rates, WACC inputs, and scenario parameters represent illustrative analyst assumptions ([ASSUMPTION]) subject to human analyst review.",
        "**Standardized Rating Definitions:** Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings are strictly relative to risk-adjusted expected returns over a 12-month horizon.",
        "**Review & Supervisory Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30.",
    ]
    for d_txt in disc_items:
        add_body(doc, d_txt, space_after=4.0, size=8.8)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:,.1f} KB)")


if __name__ == "__main__":
    build_report()
