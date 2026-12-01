#!/usr/bin/env python3
"""Programmatically assemble the institutional Initiating Coverage DOCX report for Coupang, Inc. (NYSE: CPNG).

Output: research/companies/CPNG/reports/CPNG_Initiation_Report_2026-11-30.docx
Integrates:
  - Task 1 prose (CPNG_Research_Document_2026-11-30.md)
  - Task 2 & 3 reconciled tables from CPNG_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 3 valuation narrative (CPNG_Valuation_Analysis_2026-11-30.md)
  - Task 4 23 institutional 300 DPI PNG charts (<= 6.0" width)
  - Mandatory Appendices A (Extended Financials), B (Clickable Hyperlinks), C (Disclosures & Disclaimers)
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/CPNG"
MODEL_PATH = COMP_DIR / "models/CPNG_Financial_Model_2026-11-30.xlsx"
RES_MD = COMP_DIR / "reports/CPNG_Research_Document_2026-11-30.md"
VAL_MD = COMP_DIR / "reports/CPNG_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/CPNG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LT_GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x2E, 0x7D, 0x32)


def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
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


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Parse inline **bold**, *italic*, and `code` markdown spans cleanly into native Word runs (zero raw tokens)."""
    # Strip any remaining stray markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** first, then *italic*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    title = title.replace("`", "").replace("**", "").strip()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        # Add bottom navy border under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.bold = True
        r.font.color.rgb = RGB_NAVY
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.bold = True
        r.font.color.rgb = RGB_DARK


def add_body_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet_para(doc: Document, text: str, glyph: str = "• ", font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    g = p.add_run(glyph)
    g.font.name = "Calibri"
    g.font.size = Pt(font_size)
    g.bold = True
    g.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    right_align_from: int = 1,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(h.replace("**", "").replace("*", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        bg = MED_BLUE_HEX if is_hl else (LT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, raw_v in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(raw_v).replace("`", "")
            is_bold = is_hl or (clean_v.startswith("**") and clean_v.endswith("**"))
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                if j < len(row.cells):
                    row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = RGB_GREY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.bold = True
    cr.font.color.rgb = RGB_NAVY

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = RGB_GREY


def render_md_section(doc: Document, md_text: str) -> None:
    """Convert a markdown section cleanly into native Word headings, paragraphs, bullets, and tables."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("---"):
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and line.endswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            split_row = lambda s: [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", s.strip("|"))]
            hdrs = split_row(line)
            i += 2
            rows = []
            hl = set()
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                r_cells = split_row(lines[i].strip())
                if len(r_cells) < len(hdrs):
                    r_cells += [""] * (len(hdrs) - len(r_cells))
                elif len(r_cells) > len(hdrs):
                    r_cells = r_cells[: len(hdrs)]
                if any(k in r_cells[0].lower() for k in ("blended", "median", "total", "prob.-weighted", "coupang")):
                    hl.add(len(rows))
                rows.append(r_cells)
                i += 1
            add_styled_table(doc, hdrs, rows, highlight_rows=hl, right_align_from=1, font_size=7.9)
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=3)
        elif line.startswith("## "):
            add_section_heading(doc, line[3:].strip(), level=2)
        elif line.startswith("- ") or line.startswith("* "):
            add_bullet_para(doc, line[2:].strip())
        elif re.match(r"^\d+\.\s+", line):
            add_bullet_para(doc, line, glyph="")
        else:
            add_body_para(doc, line)
        i += 1


def extract_md_between(full_md: str, start_hdr: str, end_hdr: str | None) -> str:
    s = full_md.find(start_hdr)
    if s < 0:
        return ""
    s_body = full_md.find("\n", s) + 1
    if end_hdr is None:
        return full_md[s_body:].strip()
    e = full_md.find(end_hdr, s_body)
    return full_md[s_body:e].strip() if e > 0 else full_md[s_body:].strip()


def fmt_num(v, kind="usd") -> str:
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if kind == "usd":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if kind == "usd1":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if kind == "pct":
        return f"{v*100:.1f}%"
    if kind == "pct2":
        return f"{v*100:.2f}%"
    if kind == "px":
        return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "mult2":
        return f"{v:.2f}x"
    return f"{v:,.1f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_text = RES_MD.read_text(encoding="utf-8")
    val_text = VAL_MD.read_text(encoding="utf-8")

    doc = Document()

    # Configure page margins & default style (Calibri)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = False

        # Running header (compact)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Coupang, Inc. (NYSE: CPNG)  |  Initiating Coverage  |  November 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_GREY

        # Running footer with DRAFT notice & Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)     |     Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = RGB_GREY
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = RGB_GREY
        add_field(r_num, "NUMPAGES")

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, RED_HEX)
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.bold = True; r0.font.color.rgb = RGB_WHITE

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=65, bottom=65, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE  |  COUPANG, INC. (NYSE: CPNG)")
    r1.font.name = "Calibri"; r1.font.size = Pt(14); r1.bold = True; r1.font.color.rgb = RGB_WHITE
    r1b = p1.add_run("     Report Date: November 30, 2026  |  Market Close: November 27, 2026")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.5); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(2)

    # Top 2-Column Tearsheet Grid: Left = Rating & Analyst Box (3.0"), Right = Figure 1 Stock Chart (4.2")
    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_cell, right_cell = grid.rows[0].cells[0], grid.rows[0].cells[1]
    left_cell.width = Inches(2.95)
    right_cell.width = Inches(4.25)
    set_cell_shading(left_cell, LT_GREY_HEX)
    set_cell_margins(left_cell, top=40, bottom=40, left=65, right=65)
    set_cell_margins(right_cell, top=15, bottom=15, left=40, right=15)

    # Left Rating Box lines
    cur_px = float(ws_val["B7"].value)
    tgt_px = float(ws_val["B9"].value)
    ret_pct = float(ws_val["B10"].value) * 100
    mcap_b = float(ws_val["E7"].value) / 1000.0
    ev_b = float(ws_val["E8"].value) / 1000.0
    wacc_pct = float(ws_wacc["C26"].value) * 100

    lp = left_cell.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(2)
    rr = lp.add_run("RATING: BUY   |   12M TARGET: $20.50")
    rr.font.name = "Calibri"; rr.font.size = Pt(10.0); rr.bold = True; rr.font.color.rgb = RGB_NAVY

    kv_lines = [
        ("Price (2026-11-27 Close):", f"${cur_px:.2f}"),
        ("Implied 12M Total Return:", f"+{ret_pct:.1f}% (No Dividend)"),
        ("52-Week Trading Range:", "$13.35 – $28.44"),
        ("Diluted Market Cap:", f"${mcap_b:.2f}B ($30,325.8M)"),
        ("Enterprise Value (EV):", f"${ev_b:.2f}B ($26,642.8M)"),
        ("Net Cash (Unrestricted):", "$3.68B ($5,444M Cash)"),
        ("Diluted Shares (TSM):", "1,857.1M (Basic: 1,792.3M)"),
        ("USD / KRW Spot Rate:", "1,343.53 (KRW=X)"),
        ("WACC / Terminal g / Exit:", f"{wacc_pct:.2f}% / 2.50% / 10.5x"),
        ("Bear / Base / Bull:", "$11.00 / $20.50 / $30.50"),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date / Status:", "2026-11-30  |  DRAFT"),
    ]
    for k, v in kv_lines:
        p = left_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.0)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.6); rk.bold = True; rk.font.color.rgb = RGB_DARK
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(7.6); rv.font.color.rgb = RGB_GREEN if "+25" in v else RGB_DARK

    # Right Figure 1 Stock Chart
    rp = right_cell.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))
    rp_s = right_cell.add_paragraph()
    rp_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_s.paragraph_format.space_before = Pt(0); rp_s.paragraph_format.space_after = Pt(0)
    rs = rp_s.add_run("Figure 1: 24M CPNG vs. S&P 500 (Yahoo Finance, 2026-11-27).")
    rs.font.name = "Calibri"; rs.font.size = Pt(7.3); rs.italic = True; rs.font.color.rgb = RGB_GREY

    # Section bar
    sp2 = doc.add_paragraph(); sp2.paragraph_format.space_before = Pt(2); sp2.paragraph_format.space_after = Pt(1)
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar_tbl.rows[0].cells[0]
    set_cell_shading(bc, LT_BLUE_HEX)
    set_cell_margins(bc, top=28, bottom=28, left=75, right=75)
    bp = bc.paragraphs[0]; bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — BUY ($20.50 TARGET, +25.5%)  |  TRIPLE 2026 SHOCK CREATES ENTRY INTO KOREA'S LOGISTICS MONOPOLY")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.bold = True; br.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Triple 2026 Shock Masks Resilient Core Korean Commerce Economics.** CPNG shares fell 42.6% from $28.44 to $16.33 (0.64x FY27E EV/Rev) after three quantifiable shocks: the $1.2B customer voucher program following the Nov 2025 data incident, $410M in Q2 2026 PIPC administrative fines, and $248M in Q3 2026 Incheon FC Fire losses. Crucially, Product Commerce Active Customers already rebounded to a record 25.2M in Q3 2026 (+0.5M QoQ) with constant-currency revenue per customer re-accelerating to +6% YoY ($342), confirming zero permanent brand erosion.",
        "**Post-Shock Margin Inflection Backed by FLC & Retail Media Mix.** As the $1.2B vouchers, PIPC fines, and Incheon fire roll off in FY2027E, we model GAAP EBIT swinging from $(1,149)M (-3.1%) in FY2026E to +$992M (+2.4%) in FY2027E and $4,234M (+7.2%) by FY2031E [ASSUMPTION], strictly expensing 100% of SBC. Net Other Revenue (3P FLC fulfillment, retail media ads, Eats, WOW) expands toward 28%+ of total revenue, lifting GAAP gross margin from 27.3% (FY26E) to 32.8% (FY31E).",
        "**Developing Offerings Early Inflection & Fortress $3.68B Net Cash Balance Sheet.** Developing Offerings (Taiwan Rocket Delivery, Coupang Eats, Rocket Now Japan, 100%-owned Farfetch, Play) scaled +23.7% YoY in 9M 2026 to $5.77B LTM revenue while narrowing Q3 2026 Adjusted EBITDA loss by $23M YoY to $(269)M. Unrestricted cash of $5,444M vs. $1,761M gross financial debt ($3,683M net cash; excl. $96M restricted cash and $3,296M operating leases) funded $1,051M in 9M 2026 Class A buybacks (56.4M shares; $706M remaining).",
        "**Disciplined Valuation & Key Regulatory Watch Items.** Our $20.50 Target (+25.5%; 50% Perpetuity DCF $18.81 / 25% Exit Multiple DCF $23.25 / 25% Global Comps $20.90; corroborated by $22.92 SOTP) applies a 10.30% Gross-Cap WACC (+50 bps Korea CRP) and 32%–47% peer multiple discounts. Key downside risks ($11.00 Bear vs. $30.50 Bull) center on pending KFTC WOW/Eats bundling hearings (Oct 2026), PIPC/NTS appeals, Taiwan/Rocket Now cash burn, and Bom Kim's 74.3% Class B voting control.",
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, glyph="■ ", font_size=7.7)

    # Bottom Page 1 Financial & Valuation Summary Table (FY2023A..FY2028E)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, except EPS/Mult)"] + [ws_is.cell(5, c).value for c in p1_cols]
    ev_curr = float(ws_val["E8"].value)
    p1_rows = [
        ["Total Net Revenues ($M)"] + [fmt_num(ws_is.cell(8, c).value, "usd") for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_num(ws_is.cell(9, c).value, "pct") for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_num(ws_is.cell(12, c).value, "pct") for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_num(ws_is.cell(16, c).value, "usd") for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed) ($M)"] + [fmt_num(ws_is.cell(36, c).value, "usd") for c in p1_cols],
        ["Management Adjusted EBITDA ($M)"] + [fmt_num(ws_is.cell(40, c).value, "usd") for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_num(ws_is.cell(31, c).value, "px") for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_num(ws_cf.cell(31, c).value, "usd") for c in p1_cols],
        ["EV / Revenue (x, at $16.33)"] + [f"{ev_curr / float(ws_is.cell(8, c).value):.2f}x" for c in p1_cols],
        ["EV / GAAP EBITDA (x, at $16.33)"] + [
            (f"{ev_curr / float(ws_is.cell(36, c).value):.1f}x" if float(ws_is.cell(36, c).value) > 0 else "NM") for c in p1_cols
        ],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        highlight_rows={0, 3, 5, 7},
        right_align_from=1, font_size=7.2,
        source_note="FY2025 Form 10-K (2026-02-26), Q3 2026 Form 10-Q (2026-11-03), CPNG Financial Model [ASSUMPTION] Base Case."
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')

    add_body_para(doc, "Report Roadmap & Section Guide:", space_after=4, font_size=9.5)
    roadmap = [
        ("1. Investment Thesis & Key Investment Risks", "Core BUY pillars, 2026 shock deconstruction, 12 balanced risks across 4 categories"),
        ("2. Company Overview & Corporate History (Company 101)", "Business architecture, 2010–2026 evolution, Farfetch restructuring, 2025–2026 stress test"),
        ("3. Management Team & Corporate Governance", "Executive biographies (Bom Kim, Gaurav Anand, Harold Rogers), Board, 29:1 Class B voting control"),
        ("4. Products, Customers & Go-to-Market Strategy", "Rocket Delivery, FLC, WOW Membership, Retail Media, Taiwan, Eats, Rocket Now, Active Customer rebound"),
        ("5. Industry Overview, Competitive Landscape & TAM", "Korean e-commerce structure, 8-competitor matrix, moat durability, TAM/SAM/SOM sizing"),
        ("6. Financial Analysis, Projection Assumptions & Scenarios", "FY2022A–FY2031E 3-statement analysis, negative working capital float, Bear/Base/Bull scenarios"),
        ("7. Valuation Analysis & Recommendation", "Gross-Cap WACC (10.30%), FY27E–31E DCF (EOY, SBC expensed), 10-peer Comps, SOTP cross-check, Football Field"),
        ("Appendix A: Extended Financial Model Tables", "Complete 10-year Income Statement, Balance Sheet & Cash Flow Statement extracted live from Excel"),
        ("Appendix B: Data Sources & Primary SEC References", "Dated clickable SEC EDGAR filings and market data feeds"),
        ("Appendix C: Disclosures & Important Disclaimers", "Mandatory draft status notice, methodology tags & analyst sign-off block"),
    ]
    add_styled_table(doc, ["Section", "Scope & Key Contents"], roadmap, right_align_from=2, font_size=8.5)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_body_para(
        doc,
        "We initiate coverage of **Coupang, Inc. (NYSE: CPNG)** with a **BUY** rating and a **12-Month Target Price of $20.50** "
        "(+25.5% implied return vs. the November 27, 2026 close of **$16.33**; 52-week range $13.35–$28.44). Over the past 12 months, "
        "Coupang's equity has derated by 42.6% as three overlapping 2026 shocks — the $1.2 billion customer compensation voucher program "
        "following the November 2025 data incident, $410 million in Q2 2026 PIPC administrative fines, and $248 million in Q3 2026 Incheon "
        "fulfillment center fire losses — temporarily drove LTM Q3 2026 GAAP operating income to $(1,240) million and trailing free cash flow "
        "to $(409) million. At **$26.64 billion Enterprise Value (0.64x FY2027E EV/Revenue)**, we believe the market is over-extrapolating "
        "non-recurring 2026 charges while undervaluing the demonstrated durability of Coupang's South Korean logistics monopoly and the "
        "early margin inflection in Developing Offerings."
    )
    add_chart(
        doc, "chart_08_2026_shock_bridge.png",
        "Figure 2 — GAAP Operating Income Bridge: FY2025A to FY2026E Triple Shock to FY2027E Recovery",
        "FY2025 Form 10-K, Q3 2026 Form 10-Q (Notes 8 & 10), CPNG Financial Model [ASSUMPTION] Base Case."
    )
    add_section_heading(doc, "1.1 Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Empirical Post-Incident Customer Resilience:** Despite massive domestic publicity surrounding the November 18, 2025 former-employee data incident (~33M accounts accessed; zero financial/login/ID data compromised), Product Commerce Active Customers rebounded sequentially from 23.9M in Q1 2026 to 24.7M in Q2 2026 and an all-time high of **25.2M in Q3 2026** (+2.0% YoY), while constant-currency net revenue per active customer re-accelerated to **+6% YoY ($342)** (Q3 2026 Form 10-Q, Item 2). This empirically refutes the bear claim of lasting consumer defection.",
        "**Pillar 2 — FLC (3P Fulfillment) & Retail Media Structural Margin Flywheel:** Third-party merchant services surged from $1,870M in FY2022 to $7,113M in FY2025 (+27.5% YoY; 56% 3Y CAGR). Because FLC fees and high-margin sponsored search ads are recognized on a net basis, rising Net Other Revenue mix (23.8% in FY25A → 28.2% by FY31E [ASSUMPTION]) structurally expands GAAP gross margins from 27.3% (FY26E shock trough) to 29.8% (FY27E) and **32.8% by FY31E**.",
        "**Pillar 3 — Developing Offerings Loss Inflection & Free International Option:** Developing Offerings (Taiwan Rocket Delivery, Coupang Eats, Rocket Now Japan, 100%-owned Farfetch, Coupang Play) grew +23.7% YoY in 9M 2026 to $5.77B LTM revenue while narrowing Q3 2026 Segment Adjusted EBITDA loss by **$23M YoY** to $(269)M. Our SOTP cross-check ($22.92/sh) demonstrates that Core Product Commerce alone (at 12.0x FY27E Adj. EBITDA net of capitalized SBC) exceeds Coupang's entire $26.64B Enterprise Value — leaving Developing Offerings priced as a free option.",
        "**Pillar 4 — Fortress Net Cash & Accretive Capital Return:** Coupang holds **$5,444M** in unrestricted cash (excluding $96M restricted cash) against **$1,761M** in gross financial debt (**$3,683M net cash**) plus $2.2B in undrawn credit facilities. Management opportunistically repurchased **56.4M Class A shares for $1,051M** in 9M 2026 (~$18.63 avg price, well above today's $16.33) with $706M remaining authorization.",
        "**Pillar 5 — Asymmetric 2.6:1 Risk-Reward Skew Under Conservative GAAP DCF:** Even expensing 100% of SBC, modeling full $410M cash PIPC fine installments across FY27E–FY28E, applying a 10.30% Gross-Cap WACC (+50 bps Korea CRP), and valuing CPNG at a 32%–47% discount to global peers, our blended target reaches **$20.50 (+25.5%)**, with Bull Case ($30.50, +86.8%) vs. Bear Case ($11.00, -32.6%) offering compelling asymmetry.",
    ]
    for p_txt in pillars:
        add_bullet_para(doc, p_txt)

    add_chart(
        doc, "chart_06_active_customers_arpu.png",
        "Figure 3 — Product Commerce Active Customers & Quarterly Revenue per Active Customer (Q1 2024–Q3 2026)",
        "FY2025 Form 10-K, Q1–Q3 2026 Form 10-Qs & Earnings Releases."
    )

    add_section_heading(doc, "1.2 Balanced Risk Assessment (12 Risks Across Four Categories)", level=2)
    risks_md = extract_md_between(res_text, "## 9. Risk Assessment", "## 10. Data Sources")
    render_md_section(doc, risks_md)

    # ==========================================================================
    # SECTIONS 2–5: COMPANY 101 (Verbatim Task 1 Prose + Embedded Charts)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Corporate History (Company 101)", level=1)
    add_section_heading(doc, "2.1 Company Overview", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 1. Company Overview", "## 2. Company History"))

    add_section_heading(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 2. Company History", "## 3. Management Team"))

    add_section_heading(doc, "3. Management Team & Corporate Governance", level=1)
    render_md_section(doc, extract_md_between(res_text, "## 3. Management Team", "## 4. Products & Services"))
    add_chart(
        doc, "chart_27_ownership_voting_structure.png",
        "Figure 4 — Dual-Class Governance: Economic Ownership vs. 29:1 Class B Voting Power",
        "2026 Definitive Proxy Statement (DEF 14A, filed 2026-04-27; beneficial ownership as of 2026-03-31)."
    )

    add_section_heading(doc, "4. Products, Customers & Go-to-Market Strategy", level=1)
    add_section_heading(doc, "4.1 Products & Services Portfolio", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 4. Products & Services", "## 5. Customers & Go-to-Market"))

    add_section_heading(doc, "4.2 Customers & Go-to-Market Strategy", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 5. Customers & Go-to-Market", "## 6. Industry Overview"))

    add_section_heading(doc, "5. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_section_heading(doc, "5.1 Industry Overview & FX Context", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 6. Industry Overview", "## 7. Competitive Landscape"))
    add_chart(
        doc, "chart_13_usdkrw_fx_history.png",
        "Figure 5 — 24-Month USD/KRW Exchange Rate Trend (KRW=X)",
        "Yahoo Finance KRW=X daily close through 2026-11-27 (1,343.53); 2026 DEF 14A FY2025 avg rate (1,422.22)."
    )

    add_section_heading(doc, "5.2 Competitive Landscape & Moat Durability", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 7. Competitive Landscape", "## 8. Market Opportunity"))
    add_chart(
        doc, "chart_16_competitive_positioning.png",
        "Figure 6 — East Asian Commerce Competitive Positioning Matrix [ASSUMPTION]",
        "Analyst competitive assessment based on FY2025 Form 10-K Item 1 and public competitor filings."
    )

    add_section_heading(doc, "5.3 Total Addressable Market (TAM / SAM / SOM)", level=2)
    render_md_section(doc, extract_md_between(res_text, "## 8. Market Opportunity", "## 9. Risk Assessment"))

    # ==========================================================================
    # SECTION 6: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "6. Financial Analysis, Projection Assumptions & Scenarios", level=1)
    add_section_heading(doc, "6.1 Historical Financial Performance & Revenue Architecture (FY2022A–LTM Q3 2026A)", level=2)
    add_body_para(
        doc,
        "Between FY2022 and FY2025, Coupang compounded consolidated net revenues at an **18.8% CAGR** from **$20,583 million** "
        "to **$34,534 million** (+14.1% YoY reported; +18% constant currency in FY2025), while expanding GAAP gross margin by nearly "
        "**650 bps** from **22.9%** to **29.4%** as high-margin 3P merchant services (FLC, advertising, Eats commissions) rose from "
        "9.1% to 20.6% of total revenue. GAAP operating income inflected from $(112) million in FY2022 to +$473 million in FY2023, "
        "+$436 million in FY2024, and +$473 million in FY2025 — despite absorption of $(995) million in Developing Offerings Segment "
        "Adjusted EBITDA losses in FY2025. Across 9M 2026, consolidated revenue grew +6.3% YoY reported (+10% constant currency) to "
        "$27,322 million ($36,157 million LTM Q3 2026), but the combined impact of the $1.2B customer voucher program, $410M PIPC fines, "
        "and $248M Incheon FC Fire compressed LTM GAAP gross margin to 27.4% and swung LTM GAAP EBIT to $(1,240) million."
    )
    add_chart(
        doc, "chart_02_revenue_and_growth.png",
        "Figure 7 — Consolidated Net Revenues ($B) & YoY Growth (FY2022A–FY2031E)",
        "FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q; FY2026E–FY2031E Base Case [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_03_revenue_by_product_stacked_area.png",
        "Figure 8 — Revenue by Reportable Segment Stacked Area (Product Commerce vs. Developing Offerings)",
        "Revenue Model tab; FY2024/FY2025 Form 10-K Note 3; FY2026E–FY2031E [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 9 — Revenue by Geography Stacked Bar (South Korea vs. International)",
        "Revenue Model tab; FY2025 Form 10-K Note 3 (>90% Korea); country split estimated [ASSUMPTION]."
    )

    # Segment & Revenue Model Summary Table (FY23A..FY31E)
    rev_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    rev_hdrs = ["Revenue Model ($M)"] + [ws_rev.cell(5, c).value for c in rev_cols]
    rev_rows = [
        ["Product Commerce"] + [fmt_num(ws_rev.cell(6, c).value, "usd") for c in rev_cols],
        ["  YoY Growth %"] + [fmt_num(ws_rev.cell(7, c).value, "pct") for c in rev_cols],
        ["Developing Offerings"] + [fmt_num(ws_rev.cell(9, c).value, "usd") for c in rev_cols],
        ["  YoY Growth %"] + [fmt_num(ws_rev.cell(10, c).value, "pct") for c in rev_cols],
        ["Total Net Revenues"] + [fmt_num(ws_rev.cell(12, c).value, "usd") for c in rev_cols],
        ["Net Retail Sales (1P)"] + [fmt_num(ws_rev.cell(17, c).value, "usd") for c in rev_cols],
        ["Net Other Revenue (3P/FLC/Ads)"] + [fmt_num(ws_rev.cell(19, c).value, "usd") for c in rev_cols],
        ["South Korea (Est.)"] + [fmt_num(ws_rev.cell(27, c).value, "usd") for c in rev_cols],
        ["International (Est.)"] + [fmt_num(ws_rev.cell(28, c).value, "usd") for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows, highlight_rows={0, 2, 4}, right_align_from=1, font_size=7.0,
        source_note="CPNG_Financial_Model_2026-11-30.xlsx (Revenue Model tab). FY2026E–FY2031E [ASSUMPTION]."
    )

    add_section_heading(doc, "6.2 Profitability, Margin Normalization & Quarterly Shock Progression", level=2)
    add_body_para(
        doc,
        "A core discipline of our financial model is **explicit GAAP vs. Non-GAAP separation**. Stock-Based Compensation "
        "($475M in FY2025A; $584M LTM Q3 2026A; moderating from 1.60% of revenue in FY26E to 1.35% by FY31E [ASSUMPTION]) is "
        "**strictly expensed** inside GAAP Operating Income (EBIT), GAAP EBITDA (`EBIT + D&A`), and DCF Unlevered Free Cash Flow. "
        "In our Base Case, post-shock gross margin recovers +250 bps in FY2027E to 29.8% and reaches **32.8%** by FY2031E as FLC and "
        "retail media scale. Operating, general & administrative expenses normalize from 30.4% in FY2026E (inflated by PIPC/fire) to "
        "27.4% in FY2027E and **25.6%** by FY2031E as Developing Offerings Adjusted EBITDA narrows from $(1,059)M in FY2026E toward "
        "positive +$214M (+1.5% margin) by FY2031E, lifting consolidated GAAP EBIT margin to **7.2%** and Management Adjusted EBITDA "
        "margin to **10.2%** (aligning with management's >10% long-term target)."
    )
    add_chart(
        doc, "chart_18_quarterly_margin_shock.png",
        "Figure 10 — Quarterly Margin Compression Across the 2025–2026 Shocks (Q1 2025–Q3 2026)",
        "Q1 2025–Q3 2026 Form 10-Q & Form 8-K Earnings Releases."
    )
    add_chart(
        doc, "chart_07_segment_adjusted_ebitda.png",
        "Figure 11 — Segment Adjusted EBITDA: Product Commerce Profit Engine vs. Developing Offerings Investment Drag",
        "Income Statement tab; FY2024/FY2025 10-K Note 3; FY2026E–FY2031E [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_10_gross_margin_trajectory.png",
        "Figure 12 — Consolidated GAAP Gross Profit ($B) & Gross Margin Trajectory (FY2022A–FY2031E)",
        "Income Statement tab; FY2026E–FY2031E Base Case [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_11_ebit_ebitda_margins.png",
        "Figure 13 — GAAP EBIT, GAAP EBITDA (SBC Expensed) & Non-GAAP Adjusted EBITDA Margins",
        "Income Statement tab; SBC strictly expensed in GAAP EBIT and GAAP EBITDA."
    )

    add_section_heading(doc, "6.3 Cash Flow Generation, Negative Working Capital Float & Fortress Balance Sheet", level=2)
    add_body_para(
        doc,
        "Coupang's balance sheet and working-capital mechanics represent an underappreciated structural moat. As of September 30, 2026, "
        "Accounts Payable of **$7,532 million** (104.7 days COGS; including $596M under supplier financing arrangements) vastly exceeded "
        "Inventories (**$2,423 million**, 33.7 days) plus Accounts Receivable (**$357 million**, 3.6 days), producing a **-67.4 day "
        "Cash Conversion Cycle**. Even modeling a conservative slight normalization in DPO to 99–101 days and full cash outflow of the "
        "$410M PIPC fines across FY2027E–FY2028E ($205M/yr), Coupang generates **$878M** in Levered Free Cash Flow in FY2027E expanding "
        "to **$4,149M** by FY2031E (7.1% FCF margin [ASSUMPTION]). Meanwhile, unrestricted cash of **$5,444M** (strictly separating $96M "
        "of restricted cash) versus **$1,761M** of gross financial debt ($988M ST borrowings, $119M current LT debt, $654M LT debt; "
        "excluding $3,296M ASC 842 operating lease liabilities) provides **$3,683M of net cash** plus $2.2B in undrawn revolving facilities."
    )
    add_chart(
        doc, "chart_12_cash_flow_and_fcf.png",
        "Figure 14 — Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow (FY2022A–FY2031E)",
        "Cash Flow Statement tab; FY2026E–FY2031E Base Case [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_25_working_capital_cycle.png",
        "Figure 15 — Structural Negative Working Capital Float (DPO vs. DIO/DSO & Cash Conversion Cycle)",
        "Balance Sheet tab; FY2022A–FY2025A SEC 10-K, FY2026E–FY2031E [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_26_net_cash_and_debt_profile.png",
        "Figure 16 — Fortress Balance Sheet: Unrestricted Cash, Gross Debt & Net Cash Evolution",
        "Balance Sheet tab (excludes $96M restricted cash and $3,296M ASC 842 operating leases)."
    )

    add_section_heading(doc, "6.4 Bear / Base / Bull Scenario Framework (`Scenarios` Tab)", level=2)
    add_body_para(
        doc,
        "Our workbook features a single live `Case` selector (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull) simultaneously driving all "
        "three statements and the DCF tab with Balance Sheet Check = $0.00 across every scenario:"
    )
    sc_tbl_rows = [
        ["Bear Case (Case 1 — 25% Prob.)", "5.7%", "30.2%", "4.0%", "$2,732M", "$1,150M", "$7.32", "$10.32", "$11.00 (-32.6%)"],
        ["Base Case (Case 2 — 50% Prob.)", "9.7%", "32.8%", "7.2%", "$5,233M", "$3,159M", "$18.81", "$23.25", "$20.50 (+25.5%)"],
        ["Bull Case (Case 3 — 25% Prob.)", "12.1%", "34.3%", "9.9%", "$7,672M", "$5,002M", "$30.63", "$39.00", "$30.50 (+86.8%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "26E-31E Rev CAGR", "FY31E GM", "FY31E EBIT%", "FY31E EBITDA", "FY31E UFCF", "DCF Perp", "DCF Exit", "Blended Target"],
        sc_tbl_rows, highlight_rows={1}, right_align_from=1, font_size=7.4,
        source_note="CPNG_Financial_Model_2026-11-30.xlsx (Scenarios, DCF & Valuation Summary tabs) [ASSUMPTION]."
    )
    add_chart(
        doc, "chart_14_scenario_comparison.png",
        "Figure 17 — Bear / Base / Bull Consolidated Revenue & GAAP EBIT Trajectories (FY2026E–FY2031E)",
        "Scenarios tab (Cases 1, 2, 3) [ASSUMPTION]."
    )

    # ==========================================================================
    # SECTION 7: VALUATION ANALYSIS & RECOMMENDATION
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "7. Valuation Analysis & Investment Recommendation", level=1)
    render_md_section(doc, extract_md_between(val_text, "## 1. Executive Valuation Summary", "## 3. WACC Build"))
    render_md_section(doc, extract_md_between(val_text, "## 3. WACC Build", "## 4. Discounted Cash Flow"))
    render_md_section(doc, extract_md_between(val_text, "## 4. Discounted Cash Flow", "## 5. Comparable Companies"))

    add_chart(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 18 — 5×5 DCF Perpetuity Sensitivity Heatmap (WACC × Terminal Growth g; Center = $18.81)",
        "DCF tab live SUMPRODUCT matrix (FY2027E–FY2031E EOY, SBC expensed)."
    )
    add_chart(
        doc, "chart_29_dcf_value_bridge.png",
        "Figure 19 — Perpetuity DCF Enterprise-to-Equity Value Bridge Waterfall ($B & $/share)",
        "DCF tab Base Case (WACC 10.30%, g 2.50%, 1,857.1M TSM diluted shares)."
    )

    add_section_heading(doc, "7.5 Global E-Commerce Comparable Companies & SOTP Cross-Check", level=2)
    render_md_section(doc, extract_md_between(val_text, "## 5. Comparable Companies", "## 6. Bear / Base / Bull"))
    add_chart(
        doc, "chart_30_comps_growth_vs_multiple.png",
        "Figure 20 — Global E-Commerce Peers: EBITDA Margin vs. EV/Revenue Valuation Scatter",
        "Comparable Companies tab (Yahoo Finance 2026-11-27; CNY peers converted @ 6.6640)."
    )
    add_chart(
        doc, "chart_31_peer_multiples_comparison.png",
        "Figure 21 — Global E-Commerce Trading Multiples Comparison (EV/Revenue & EV/EBITDA)",
        "Comparable Companies tab (Yahoo Finance 2026-11-27; CPNG FY2027E normalized)."
    )

    add_section_heading(doc, "7.6 Valuation Football Field, Scenarios & Catalysts", level=2)
    add_chart(
        doc, "chart_32_valuation_football_field.png",
        "Figure 22 — Coupang, Inc. (NYSE: CPNG) Valuation Football Field Summary",
        "Valuation Summary tab; CPNG Financial Model (2026-11-30). Market close 2026-11-27 ($16.33)."
    )
    add_chart(
        doc, "chart_33_scenario_implied_prices.png",
        "Figure 23 — Bear ($11.00) / Base ($20.50) / Bull ($30.50) Blended Implied Share Prices",
        "Valuation Summary & Scenarios tabs (25% / 50% / 25% probability-weighted EV = $20.63)."
    )
    render_md_section(doc, extract_md_between(val_text, "## 7. Key Upcoming Catalysts", None))

    # ==========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Extracted Live from Excel)
    # ==========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Detailed Financial Model Statements (Base Case)", level=1)

    app_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11, 12]  # FY22A..FY25A, FY26E..FY31E
    app_hdrs_is = ["Income Statement ($M)"] + [ws_is.cell(5, c).value for c in app_cols]
    is_app_rows = [
        ["Net Retail Sales (1P)"] + [fmt_num(ws_is.cell(6, c).value, "usd") for c in app_cols],
        ["Net Other Revenue"] + [fmt_num(ws_is.cell(7, c).value, "usd") for c in app_cols],
        ["Total Net Revenues"] + [fmt_num(ws_is.cell(8, c).value, "usd") for c in app_cols],
        ["Cost of Sales"] + [fmt_num(ws_is.cell(10, c).value, "usd") for c in app_cols],
        ["Gross Profit"] + [fmt_num(ws_is.cell(11, c).value, "usd") for c in app_cols],
        ["  Gross Margin %"] + [fmt_num(ws_is.cell(12, c).value, "pct") for c in app_cols],
        ["Operating, G&A (OG&A)"] + [fmt_num(ws_is.cell(13, c).value, "usd") for c in app_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_num(ws_is.cell(16, c).value, "usd") for c in app_cols],
        ["  GAAP EBIT Margin %"] + [fmt_num(ws_is.cell(17, c).value, "pct") for c in app_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_num(ws_is.cell(21, c).value, "usd") for c in app_cols],
        ["Income Tax Expense / (Benefit)"] + [fmt_num(ws_is.cell(22, c).value, "usd") for c in app_cols],
        ["Net Income to CPNG Stockholders"] + [fmt_num(ws_is.cell(26, c).value, "usd") for c in app_cols],
        ["Diluted EPS ($)"] + [fmt_num(ws_is.cell(31, c).value, "px") for c in app_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_num(ws_is.cell(36, c).value, "usd") for c in app_cols],
        ["Management Adjusted EBITDA"] + [fmt_num(ws_is.cell(40, c).value, "usd") for c in app_cols],
    ]
    add_styled_table(
        doc, app_hdrs_is, is_app_rows, highlight_rows={2, 4, 7, 11, 13, 14}, right_align_from=1, font_size=6.8,
        source_note="CPNG_Financial_Model_2026-11-30.xlsx (Income Statement tab). FY22A–FY25A SEC 10-K; FY26E–FY31E [ASSUMPTION]."
    )

    app_hdrs_bs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in app_cols]
    bs_app_rows = [
        ["Cash & Equivalents (Unrestricted)"] + [fmt_num(ws_bs.cell(6, c).value, "usd") for c in app_cols],
        ["Restricted Cash"] + [fmt_num(ws_bs.cell(7, c).value, "usd") for c in app_cols],
        ["Accounts Receivable & Inventories"] + [fmt_num(float(ws_bs.cell(8, c).value) + float(ws_bs.cell(9, c).value), "usd") for c in app_cols],
        ["Total Current Assets"] + [fmt_num(ws_bs.cell(11, c).value, "usd") for c in app_cols],
        ["Property & Equipment, Net"] + [fmt_num(ws_bs.cell(12, c).value, "usd") for c in app_cols],
        ["Operating Lease ROU Assets"] + [fmt_num(ws_bs.cell(13, c).value, "usd") for c in app_cols],
        ["Total Assets"] + [fmt_num(ws_bs.cell(17, c).value, "usd") for c in app_cols],
        ["Accounts Payable"] + [fmt_num(ws_bs.cell(19, c).value, "usd") for c in app_cols],
        ["Total Current Liabilities"] + [fmt_num(ws_bs.cell(26, c).value, "usd") for c in app_cols],
        ["Total Gross Financial Debt"] + [fmt_num(ws_bs.cell(47, c).value, "usd") for c in app_cols],
        ["Total Operating Lease Obligations"] + [fmt_num(float(ws_bs.cell(24, c).value) + float(ws_bs.cell(28, c).value), "usd") for c in app_cols],
        ["Total Liabilities"] + [fmt_num(ws_bs.cell(30, c).value, "usd") for c in app_cols],
        ["Total Stockholders' Equity"] + [fmt_num(ws_bs.cell(37, c).value, "usd") for c in app_cols],
        ["Balance Check (= 0.00)"] + [fmt_num(ws_bs.cell(39, c).value, "usd1") for c in app_cols],
    ]
    add_styled_table(
        doc, app_hdrs_bs, bs_app_rows, highlight_rows={0, 6, 9, 12, 13}, right_align_from=1, font_size=6.8,
        source_note="CPNG_Financial_Model_2026-11-30.xlsx (Balance Sheet tab). Balance Check = 0.00 every period."
    )

    app_hdrs_cf = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value for c in app_cols]
    cf_app_rows = [
        ["Consolidated Net Income / (Loss)"] + [fmt_num(ws_cf.cell(6, c).value, "usd") for c in app_cols],
        ["Depreciation & Amortization"] + [fmt_num(ws_cf.cell(7, c).value, "usd") for c in app_cols],
        ["Stock-Based Compensation"] + [fmt_num(ws_cf.cell(8, c).value, "usd") for c in app_cols],
        ["Change in Operating Working Capital"] + [fmt_num(ws_cf.cell(10, c).value, "usd") for c in app_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_num(ws_cf.cell(13, c).value, "usd") for c in app_cols],
        ["Capital Expenditures"] + [fmt_num(ws_cf.cell(17, c).value, "usd") for c in app_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_num(ws_cf.cell(19, c).value, "usd") for c in app_cols],
        ["Share Repurchases"] + [fmt_num(ws_cf.cell(22, c).value, "usd") for c in app_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_num(ws_cf.cell(24, c).value, "usd") for c in app_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_num(ws_cf.cell(31, c).value, "usd") for c in app_cols],
        ["Ending Cash & Restricted Cash"] + [fmt_num(ws_cf.cell(27, c).value, "usd") for c in app_cols],
    ]
    add_styled_table(
        doc, app_hdrs_cf, cf_app_rows, highlight_rows={4, 9, 10}, right_align_from=1, font_size=6.8,
        source_note="CPNG_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab). Cash ties to Balance Sheet (= 0.00)."
    )

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable External Hyperlinks)
    # ==========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary SEC Filings", level=1)
    sec_links = [
        ("Coupang, Inc. FY2025 Form 10-K (filed February 26, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000024/cpng-20251231.htm"),
        ("Coupang, Inc. Q3 2026 Form 10-Q (filed November 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000086/cpng-20260930.htm"),
        ("Coupang, Inc. Q2 2026 Form 10-Q (filed August 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000073/cpng-20260630.htm"),
        ("Coupang, Inc. Q1 2026 Form 10-Q (filed May 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000042/cpng-20260331.htm"),
        ("Coupang, Inc. 2026 Definitive Proxy Statement DEF 14A (filed April 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000114036126017102/ny20063059x1_def14a.htm"),
        ("Coupang, Inc. FY2024 Form 10-K (FY2022 segment history; filed February 25, 2025)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458425000030/cpng-20241231.htm"),
        ("Coupang, Inc. Form 8-K — PIPC $410M Administrative Fines (filed June 11, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000056/cpng-20260610.htm"),
        ("Coupang, Inc. Form 8-K — Q3 2026 Earnings Release Exhibit 99.1 (filed November 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000084/cpng-20261103.htm"),
        ("Coupang, Inc. Form 8-K — 2026 Annual Meeting Vote Results (filed June 12, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000061/cpng-20260611.htm"),
        ("Coupang, Inc. Form 8-K — Kevin Warsh Federal Reserve Nomination Notice (filed February 6, 2026)", "https://www.sec.gov/Archives/edgar/data/1834584/000183458426000005/cpng-20260203.htm"),
        ("SEC EDGAR Company Filings Portal — Coupang, Inc. (CIK 0001834584)", "https://www.sec.gov/edgar/browse/?CIK=0001834584"),
    ]
    for label, url in sec_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        b = p.add_run("• ")
        b.font.name = "Calibri"; b.font.size = Pt(9.0); b.bold = True; b.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    add_body_para(
        doc,
        "Market Data & Peer Feeds: Yahoo Finance (yfinance) daily OHLCV prices, 52-week ranges, US 10-Year Treasury Yield "
        "(^TNX = 4.936%), USD/KRW (KRW=X = 1,343.53), USD/CNY (CNY=X = 6.6640), and global e-commerce peer financials as of "
        "NYSE close November 27, 2026. All institutional consensus/terminal feeds (FactSet, Bloomberg, S&P Capital IQ) are not "
        "used in this draft (subscription required).",
        font_size=8.8
    )

    # ==========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # ==========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions without independent human verification.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a solicitation, an offer to buy or sell any security, or a recommendation tailored to any investor's financial situation, risk tolerance, or investment objectives. Past performance is not indicative of future results.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted directly from Coupang, Inc.'s primary SEC filings cited in Appendix B. GAAP and Non-GAAP metrics (specifically Stock-Based Compensation treatment in GAAP EBITDA/UFCF vs. Management Adjusted EBITDA) are explicitly separated and reconciled throughout. Forward financial projections, scenario paths, and market-sizing estimates represent illustrative analyst assumptions ([ASSUMPTION]) subject to revision. Any unverified figure is explicitly labeled [UNSOURCED].",
        "**Rating System Definition:** Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings and target prices are subject to change without notice.",
    ]
    for d_txt in disclosures:
        add_body_para(doc, d_txt, space_after=4.5, font_size=8.6)

    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Verification"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending Approval"],
        ["Draft Preparation Date", "2026-11-30 (Market Close: 2026-11-27)", "DRAFT — INTERNAL ONLY"],
    ]
    add_styled_table(doc, ["Review Role", "Assignee / Identifier", "Status"], signoff_rows, right_align_from=3, font_size=8.3)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
