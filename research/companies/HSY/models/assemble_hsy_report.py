#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage Draft Report (.docx)
for The Hershey Company (NYSE: HSY).

Output: research/companies/HSY/reports/HSY_Initiation_Report_2026-11-30.docx
Reads strictly from:
  - research/companies/HSY/models/HSY_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/HSY/reports/HSY_Research_Document_2026-11-30.md
  - research/companies/HSY/reports/HSY_Valuation_Analysis_2026-11-30.md
  - research/companies/HSY/thesis.md
  - research/companies/HSY/reports/charts/*.png (23 charts @ 300 DPI)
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
HSY_DIR = REPO_ROOT / "research" / "companies" / "HSY"
MODEL_PATH = HSY_DIR / "models" / "HSY_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = HSY_DIR / "reports" / "HSY_Research_Document_2026-11-30.md"
CHARTS_DIR = HSY_DIR / "reports" / "charts"
OUT_DOCX = HSY_DIR / "reports" / "HSY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
DRAFT_BG_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tc_pr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tbl_pr.append(borders)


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
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly into Word runs with ZERO raw markdown left."""
    clean = text.replace("`", "")
    # Split by **...** first, then *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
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
            r = p.add_run(tok.replace("**", "").replace("*", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_heading(doc, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(5)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        # Bottom border under H1
        p_pr = p._p.get_or_add_pPr()
        p_bdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        p_pr.append(p_bdr)
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(7)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_p(doc, text: str, space_after: float = 5.0, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc, text: str, symbol: str = "• ", font_size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 6.0) -> None:
    img_path = CHARTS_DIR / fname
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(7)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(2)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(7)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    source: str | None = None,
    title: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    tr_pr = hdr_row._tr.get_or_add_trPr()
    tr_pr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h_txt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_txt)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, r_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = MED_BLUE_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(r_vals):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            pad_v = 20 if font_size <= 7.5 else 35
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB


def fmt_curr(v: float, dec: int = 1) -> str:
    if v < 0:
        return f"({abs(v):,.{dec}f})"
    return f"{v:,.{dec}f}"


def fmt_pct(v: float, dec: int = 1) -> str:
    return f"{v * 100:.{dec}f}%"


def fmt_price(v: float) -> str:
    return f"${v:,.2f}"


def render_md_section(doc, md_text: str, chart_hooks: dict[str, list[tuple[str, str, str]]] | None = None) -> None:
    """Convert Markdown prose, subheadings, bullets, and tables into native Word styles (0 raw tokens)."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in line.strip("|").split("|")]
            t_rows = []
            bold_r = set()
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells):
                    bold_r.add(len(t_rows))
                t_rows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells])
                i += 1
            add_styled_table(doc, hdrs, t_rows, bold_rows=bold_r, font_size=8.0)
            continue
        if line.startswith("#### "):
            add_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            ht = line[4:].strip()
            add_heading(doc, ht, level=2)
            i += 1
            continue
        if line.startswith("## "):
            ht = line[3:].strip()
            add_heading(doc, ht, level=1)
            if ht in chart_hooks:
                for fn, cap, src in chart_hooks[ht]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", line), symbol="▪ ")
            i += 1
            continue
        if line.startswith(">"):
            add_body_p(doc, line.lstrip("> ").strip(), font_size=9.0)
            i += 1
            continue
        add_body_p(doc, line)
        i += 1


def extract_md_sections(md_path: Path) -> dict[str, str]:
    txt = md_path.read_text(encoding="utf-8")
    parts = re.split(r"(?m)^## ", txt)
    out = {}
    for p in parts[1:]:
        nl = p.find("\n")
        if nl != -1:
            hdr = p[:nl].strip()
            body = p[nl + 1:].strip()
            out[hdr] = body
    return out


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

    doc = Document()

    # Page setup: Standard Letter, 0.75" left/right, 0.70" top/bottom (gives 7.0" usable width; charts <= 6.0")
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.different_first_page_header_footer = True

    # Base Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header & Footer (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("THE HERSHEY COMPANY (NYSE: HSY)  |  INITIATING COVERAGE — HOLD ($208.00)  |  DRAFT")
    hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = GREY_RGB

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = GREY_RGB
    r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = GREY_RGB
    add_field(r_pg, "PAGE")
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = GREY_RGB
    r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8.0); r_num.font.color.rgb = GREY_RGB
    add_field(r_num, "NUMPAGES")

    # First Page Footer
    fp1 = sec.first_page_footer.paragraphs[0]
    fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr_p1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
    fr_p1.font.name = "Calibri"; fr_p1.font.size = Pt(7.8); fr_p1.font.bold = True; fr_p1.font.color.rgb = RED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.cell(0, 0)
    shade_cell(c0, DRAFT_BG_HEX)
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = RED_RGB

    c1 = b_tbl.cell(1, 0)
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   THE HERSHEY COMPANY (NYSE: HSY)")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.font.bold = True; r1a.font.color.rgb = WHITE_RGB
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(2); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Consumer Staples — Confectionery & Salty Snacks   |   Report Date: November 30, 2026 (Market Close: November 27, 2026)   |   SEC CIK: 0000047111")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.5); r1b.font.italic = True; r1b.font.color.rgb = WHITE_RGB

    sp_tiny = doc.add_paragraph(); sp_tiny.paragraph_format.space_before = Pt(3); sp_tiny.paragraph_format.space_after = Pt(3)

    # Top Tearsheet 2-Column Layout: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
    curr_px = float(ws_wacc["C7"].value)
    tgt_px = float(ws_val["C10"].value)
    ret_pct = float(ws_val["C11"].value) * 100
    rating_str = str(ws_val["C12"].value)
    mcap_m = float(ws_wacc["C14"].value)
    ev_m = float(ws_wacc["C19"].value)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c = top_tbl.cell(0, 0); right_c = top_tbl.cell(0, 1)
    left_c.width = Inches(2.9); right_c.width = Inches(4.1)
    shade_cell(left_c, LT_BLUE_HEX)
    set_cell_margins(left_c, top=55, bottom=55, left=75, right=75)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    kv_lines = [
        ("Rating:", f"{rating_str.upper()} (Buy >= +15% / Hold -10%..+15%)"),
        ("Price (2026-11-27):", f"${curr_px:,.2f}"),
        ("12M Price Target:", f"${tgt_px:,.2f} ({ret_pct:+.1f}%)"),
        ("52-Week Range:", "$156.16 – $239.48"),
        ("Market Cap (Diluted):", f"${mcap_m:,.1f}M (${mcap_m/1000:.2f}B)"),
        ("Enterprise Value:", f"${ev_m:,.1f}M (${ev_m/1000:.2f}B)"),
        ("Bear / Base / Bull:", "$140.00 / $208.00 / $278.00"),
        ("WACC / g / Exit Mult:", "6.39% / 2.00% / 12.5x"),
        ("Dividend Yield (Fwd):", "~3.1% ($5.70 LTM DPS)"),
        ("Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date / Status:", "2026-11-30  |  DRAFT ONLY"),
    ]
    for idx_kv, (k, v) in enumerate(kv_lines):
        pk = left_c.paragraphs[0] if idx_kv == 0 else left_c.add_paragraph()
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(2.0)
        rk = pk.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = pk.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.bold = (idx_kv in (0, 2)); rv.font.color.rgb = DARK_RGB

    pr = right_c.paragraphs[0]
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(2)
    pr_run = pr.add_run("Figure 1 — HSY 24M Indexed Stock Performance vs. S&P 500, XLP & MDLZ")
    pr_run.font.name = "Calibri"; pr_run.font.size = Pt(8.3); pr_run.font.bold = True; pr_run.font.color.rgb = NAVY_RGB
    pr_img = right_c.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.65))
    pr_src = right_c.add_paragraph()
    pr_src.paragraph_format.space_before = Pt(0); pr_src.paragraph_format.space_after = Pt(0)
    pr_sr = pr_src.add_run("Source: Yahoo Finance daily close through 2026-11-27.")
    pr_sr.font.name = "Calibri"; pr_sr.font.size = Pt(7.2); pr_sr.font.italic = True; pr_sr.font.color.rgb = GREY_RGB

    # Section Headline Bar
    hb = doc.add_table(rows=1, cols=1)
    hb.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hb.cell(0, 0)
    shade_cell(hc, NAVY_HEX)
    set_cell_margins(hc, top=32, bottom=32, left=80, right=80)
    hp1 = hc.paragraphs[0]; hp1.paragraph_format.space_before = Pt(0); hp1.paragraph_format.space_after = Pt(0)
    hr1 = hp1.add_run("INITIATING COVERAGE — HOLD ($208.00) | COCOA INFLECTION MEETS ELASTICITY REALITY; AWAIT VOLUME STABILIZATION")
    hr1.font.name = "Calibri"; hr1.font.size = Pt(9.2); hr1.font.bold = True; hr1.font.color.rgb = WHITE_RGB

    sp_b = doc.add_paragraph(); sp_b.paragraph_format.space_before = Pt(1); sp_b.paragraph_format.space_after = Pt(1)

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Cocoa Normalization Drives Sharp Margin Inflection with Multi-Quarter Visibility.** ICE cocoa futures (CC=F) fell 57.1% from their Dec 18, 2024 peak ($12,565/MT) to $5,385/MT as of Nov 27, 2026. Coupled with +13% NA Confectionery pricing and $100M incremental FY2026 AAA savings ($400M run-rate target), Q3 FY2026 GAAP gross margin surged +1,350 bps YoY to 46.1% (Non-GAAP 42.7%, +1,090 bps). Critically, $596.3M of cumulative unallocated commodity derivative gains ($410.5M reclassifying over the next 12M per Q3 10-Q Note 13) underpin our Base Case GAAP gross margin recovery from 33.5% (FY25A) to 41.1% (FY26E), 41.8% (FY27E), and 43.5% (FY30E) [ASSUMPTION].",
        "**Severe Price Elasticity (-11% Q3 Volume) & International Losses Temper Near-Term Upside.** Aggressive list pricing triggered -11% NA Confectionery volume contraction in Q3 FY2026 (-8% 9M 2026) and modest U.S. CMG market share loss (+0.8% takeaway). Meanwhile, International posted a (13.3)% Q3 segment margin ($(30.0)M loss) on -14% volume. With cocoa still ~2.2x 2022 averages ($2,459/MT) and CEO Kirk Tanner boosting Q3 advertising +17.1% YoY to repair velocity, volume stabilization remains the decisive catalyst.",
        "**Salty Snacks ($1.49B LTM) & Post-ERP Free Cash Flow Provide Secular Cushion.** The $769.1M acquisition of LesserEvil (Nov 2025) lifted NA Salty Snacks to 12.1% of LTM revenue (+22.3% YoY in Q3) alongside #1 pretzel brand Dot's and SkinnyPop, though Q3 segment margin compressed to 12.1% on freight/marketing investment. Post-S/4HANA CapEx normalization (~$450M FY26E vs. $771M FY23A) supports >$2.0B annual Levered FCF from FY27E+ and resumed buybacks ($439.4M in 9M 2026).",
        "**Initiate at Hold with $208.00 12M Target (+13.8% Upside); 79.0% Trust Control Caps Takeout Optionality.** Blending 50% DCF Perpetuity ($231.97; WACC 6.39%, g 2.00%, EOY), 25% DCF Exit Multiple ($193.24 at 12.5x FY30E EBITDA), and 25% Trading Comps ($175.41 at 12.5x FY27E EBITDA) yields $208.15 (rounded $208.00; Bear $140 / Bull $278). At 13.0x FY27E EBITDA vs. 10.4x 10-peer median and 0% M&A takeout weight (Hershey Trust 79.0% voting control), risk/reward is balanced.",
    ]
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, symbol="■ ", font_size=7.9, space_after=2.2)

    # Bottom Page 1 Financial & Valuation Summary Table (Cols D..I: FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E)
    p1_cols = ["D", "E", "F", "G", "H", "I"]
    p1_hdrs = ["Financial & Valuation Summary ($M, except EPS)"] + [ws_is[f"{c}5"].value for c in p1_cols]
    p1_rows = [
        ["Net Sales ($M)"] + [fmt_curr(ws_is[f"{c}6"].value) for c in p1_cols],
        ["Net Sales Growth (%)"] + [fmt_pct(ws_is[f"{c}7"].value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is[f"{c}10"].value) for c in p1_cols],
        ["Non-GAAP Adj. Gross Margin (%)"] + [fmt_pct(ws_is[f"{c}37"].value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_curr(ws_is[f"{c}29"].value) for c in p1_cols],
        ["GAAP EBITDA Margin (%)"] + [fmt_pct(ws_is[f"{c}30"].value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_price(ws_is[f"{c}24"].value) for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($/sh)"] + [fmt_price(ws_is[f"{c}40"].value) for c in p1_cols],
        ["EV / EBITDA (x, at $182.77)"] + [f"{ev_m / ws_is[f'{c}29'].value:.1f}x" for c in p1_cols],
        ["P / E (GAAP EPS, at $182.77)"] + [f"{curr_px / ws_is[f'{c}24'].value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 4, 6}, highlight_rows={6}, font_size=7.2,
        source="HSY FY2024–FY2025 Form 10-K, Q3 FY2026 Form 10-Q, internal draft model (HSY_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(10)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (or export via LibreOffice) to refresh page numbers.", font_size=8.2)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    add_heading(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_body_p(
        doc,
        "We initiate coverage of The Hershey Company (NYSE: HSY) with a **Hold** rating and a **12-month Price Target of $208.00**, "
        "implying **+13.8% capital appreciation** from the November 27, 2026 closing price of **$182.77** (plus a ~3.1% forward cash dividend yield). "
        "Our institutional thesis evaluates the tug-of-war between a powerful, high-visibility **2026–2028 cocoa cost normalization and margin recovery cycle** "
        "versus **elevated North America Confectionery price elasticity (-11% Q3 2026 volume)**, International operating losses, C-suite turnover, and a "
        "valuation (13.0x FY2027E EBITDA; 19.6x FY2027E GAAP EPS) that already embeds a meaningful premium over U.S. packaged food peers (10.4x EV/EBITDA median).",
    )

    add_heading(doc, "Five Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Cocoa Commodity Cycle Has Inflected Decisively, Backed by $410.5M Derivative Visibility:** After ICE cocoa futures (CC=F) surged >400% from $2,459/MT (FY2022 avg) to $12,565/MT (Dec 18, 2024), futures fell 57.1% to $5,385/MT by Nov 27, 2026 (2026 YTD avg: $4,671/MT). Hershey's Q3 FY2026 GAAP gross margin jumped +1,350 bps YoY to 46.1% (Non-GAAP 42.7%, +1,090 bps). Note 13 of the Q3 FY2026 Form 10-Q discloses $596.3M in cumulative unallocated commodity derivative mark-to-market gains—of which $410.5M is scheduled to reclassify into segment income over the next 12 months—creating exceptional near-term gross margin visibility even before lower spot cocoa cycles through physical inventory.",
        "**Pillar 2 — Advancing Agility & Automation ($400M Savings) & Post-ERP CapEx Normalization Unlock >$2.0B FCF:** Following completion of its global SAP S/4HANA ERP rollout in April 2024, Hershey stepped CapEx down from $771.1M (FY2023A) to $454.6M (FY2025A) and ~$450M (FY2026E guidance). Simultaneously, the AAA productivity initiative is on track to deliver $400M in ongoing annual savings by year-end 2026 (~$100M incremental in FY2026), propelling Base Case Levered FCF from $1,834.8M (FY2026E) to $2,435.2M (FY2030E) [ASSUMPTION] and funding both dividend growth and resumed share repurchases ($439.4M in 9M 2026).",
        "**Pillar 3 — Salty Snacks ($1.49B LTM) Builds a Durable, Non-Cocoa Growth Engine:** Acquiring LesserEvil (Nov 18, 2025; $769.1M initial cash) expanded NA Salty Snacks to 12.1% of LTM net sales (+22.3% YoY in Q3 2026) alongside #1 pretzel brand Dot's Homestyle Pretzels and SkinnyPop. While Q3 segment margin compressed -590 bps to 12.1% due to freight, manufacturing, and marketing investments, scaling LesserEvil across national mass/club/C-store channels positions Salty Snacks to approach ~15% of consolidated sales by FY2030E with margin recovery back toward 16%–19% [ASSUMPTION].",
        "**Pillar 4 — Price Elasticity (-11% Q3 NA Confectionery Volume) & International Losses Prevent a Buy Rating Today:** Double-digit NA Confectionery list pricing (+13% in 9M 2026) defended gross profit dollars but triggered -8% 9M (-11% Q3) volume declines and modest U.S. CMG market share loss (+0.8% takeaway vs. prior-year Reese's innovation lap). Concurrently, International posted a $(30.0)M Q3 segment loss (-13.3% margin). Until volume trends stabilize above -2% without promotional givebacks, multiple expansion beyond 13x–14x EBITDA will remain capped.",
        "**Pillar 5 — C-Suite Renewal & 79.0% Hershey Trust Control Reinforce Standalone Discipline:** CEO Kirk Tanner (joined Aug 2025, ex-Wendy's/PepsiCo) and newly appointed CFO Dave Hulays (Sep 2, 2026, 14-yr Hershey veteran) bring complementary commercial and financial rigor, though the President of U.S. Confection seat remains open following Andrew Archambault's May 2026 departure. Hershey Trust Company's 79.0% aggregate voting power safeguards the dividend and brand franchise while permanently removing hostile takeover optionality (0% M&A weight in our target price).",
    ]
    for pt in pillars:
        add_bullet_p(doc, pt, symbol="■ ")

    add_chart(
        doc, "chart_05_cocoa_futures_and_margin_cycle.png",
        "Figure 5 — ICE Cocoa Futures Cycle ($/MT) vs. Hershey Non-GAAP Gross Margin Recovery (2022–Nov 2026)",
        "Yahoo Finance ICE Cocoa Futures (CC=F) through 2026-11-27; HSY Q4 FY2025 & Q3 FY2026 Earnings Releases.",
    )

    # Thesis Scorecard Table
    sc_hdrs = ["Thesis Pillar", "Falsifiable Milestone", "Current Status (Q3 FY2026)", "Trend"]
    sc_rows = [
        ["1. Cocoa Normalization", "Adj. GM >= 41.8% (FY27E) & 43.5% (FY30E); cocoa <$5,500/MT", "On Track: Q3 Adj. GM 42.7% (+1,090 bps); cocoa $5,385/MT", "Improving"],
        ["2. Volume Elasticity", "NA Confectionery volume narrows from -11% to >-2% in H1 27", "Lagging: Q3 NA Conf. volume -11% on +13% pricing", "Concerning"],
        ["3. Salty Snacks & LesserEvil", "Segment margin rebounds from 12.1% toward 16%–19%", "Mixed: Sales +22.3% (+20 pts M&A), but margin -590 bps", "Watch"],
        ["4. AAA & FCF Conversion", "$400M AAA run-rate savings; CapEx ~$450M; FCF >$2.0B FY27E+", "On Track: ~$100M FY26 savings; 9M26 CFO $1.64B (+21%)", "Improving"],
        ["5. C-Suite & Int'l Reset", "Fill U.S. Confection President; Int'l returns to positive EBIT", "Early: CFO Hulays appointed Sep 26; Int'l -13.3% Q3 mgn", "Watch"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows, title="Table 1 — Living Investment Thesis Scorecard (As of November 30, 2026)",
        source="HSY Q3 FY2026 Form 10-Q & Earnings Release (2026-10-29), internal thesis tracker (thesis.md).",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM PROSE FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "2. COMPANY OVERVIEW & INDUSTRY ANALYSIS (COMPANY 101)", level=1)
    t1_secs = extract_md_sections(RESEARCH_MD)

    sec_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview", [("chart_08_segment_margin_evolution.png", "Figure 6 — Segment Operating Margin Divergence (FY2022A–LTM Q3 2026A)", "HSY FY2024–FY2025 Form 10-K Note 13 & Q3 FY2026 Form 10-Q Note 13.")]),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", []),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", [("chart_27_voting_vs_economic_ownership.png", "Figure 17 — Dual-Class Governance: Hershey Trust Economic (28.2%) vs. Voting Control (79.0%)", "HSY 2026 DEF 14A (filed 2026-03-25, p. 47).")]),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Brands & Pricing Architecture", []),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Distribution & Go-to-Market", []),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Structure & Secular Trends", []),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", [
            ("chart_16_competitive_positioning_matrix.png", "Figure 13 — Competitive Positioning: LTM EBITDA Margin vs. Revenue Growth", "Yahoo Finance peer metrics (Nov 2026) & HSY Q3 FY2026 Form 10-Q."),
            ("chart_18_peer_margin_benchmarking.png", "Figure 14 — Profitability Benchmarking: HSY (#1 EBITDA Margin) vs. 10 Global Peers", "Yahoo Finance peer metrics (Nov 2026) & HSY Q3 FY2026 Form 10-Q."),
        ]),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Addressable Market Opportunity (TAM / SAM)", [("chart_15_tam_and_sam_sizing.png", "Figure 12 — Addressable Market Opportunity (TAM / SAM) vs. Hershey LTM Scale", "Internal TAM/SAM estimates [ASSUMPTION] & HSY Q3 FY2026 Form 10-Q.")]),
        ("9. RISK ASSESSMENT", "2.9 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", []),
    ]
    for orig_key, new_title, charts_after in sec_map:
        if orig_key in t1_secs:
            add_heading(doc, new_title, level=2)
            render_md_section(doc, t1_secs[orig_key])
            for fn, cap, src in charts_after:
                add_chart(doc, fn, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading(doc, "3.1 Historical Financial Performance & Commodity-Cycle Distortion (FY2022A–LTM Q3 2026A)", level=2)
    add_body_p(
        doc,
        "Hershey's historical P&L across FY2022A–LTM Q3 2026A demonstrates resilient underlying brand pricing power masked by extreme commodity derivative accounting volatility. "
        "Consolidated net sales compounded at **+4.1% annually** from $10,419.3M (FY2022A) to $12,258.0M (LTM Q3 2026A), led by North America Salty Snacks expanding from $1,029.4M (9.9% mix) "
        "to $1,487.6M (12.1% mix) following the *Dot's*, *Weaver*, and *LesserEvil* acquisitions. However, GAAP gross margin swung wildly from **47.3% in FY2024A** (inflated by $460.4M of unallocated "
        "commodity derivative MTM gains) down to **33.5% in FY2025A** (depressed by $423.2M of MTM losses plus peak physical cocoa costs), before rebounding sharply to **41.9% LTM Q3 2026A** "
        "(including 46.1% GAAP / 42.7% Non-GAAP in Q3 2026). Stripping out MTM noise, Non-GAAP gross margin dipped from 45.3% (FY2023A) to 37.2% (FY2025A) and recovered to 41.6% in 9M 2026.",
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales ($M) & YoY Growth Trajectory (FY2022A–FY2030E)", "HSY FY2024–FY2025 Form 10-K; FY2026E–FY2030E internal draft model [ASSUMPTION].")

    # Segment & Geography Revenue Table (Cols C, D, E, F, H, I, J, K, L)
    ann_cols = ["C", "D", "E", "F", "H", "I", "J", "K", "L"]
    rev_hdrs = ["Segment & Geographic Net Sales ($M)"] + [ws_rev[f"{c}5"].value for c in ann_cols]
    rev_rows = [
        ["North America Confectionery"] + [fmt_curr(ws_rev[f"{c}6"].value) for c in ann_cols],
        ["North America Salty Snacks"] + [fmt_curr(ws_rev[f"{c}7"].value) for c in ann_cols],
        ["International"] + [fmt_curr(ws_rev[f"{c}8"].value) for c in ann_cols],
        ["Total Consolidated Net Sales"] + [fmt_curr(ws_rev[f"{c}9"].value) for c in ann_cols],
        ["Consolidated YoY Growth %"] + ["N/A"] + [fmt_pct(ws_rev[f"{c}14"].value) for c in ann_cols[1:]],
        ["United States"] + [fmt_curr(ws_rev[f"{c}22"].value) for c in ann_cols],
        ["All Other Countries"] + [fmt_curr(ws_rev[f"{c}23"].value) for c in ann_cols],
        ["United States % of Total"] + [fmt_pct(ws_rev[f"{c}25"].value) for c in ann_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows, bold_rows={3, 4}, highlight_rows={3}, font_size=7.4,
        title="Table 2 — Revenue Model by Reportable Segment & Geography (FY2022A–FY2030E, Base Case)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Revenue Model tab); SEC 10-K Note 13 actuals & Base Case projections [ASSUMPTION].",
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Reportable Segment (Stacked Area, FY2022A–FY2030E)", "HSY FY2024–FY2025 Form 10-K Note 13; FY2026E–FY2030E internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography: United States vs. All Other Countries (FY2022A–FY2030E)", "HSY FY2024–FY2025 Form 10-K Note 13; FY2026E–FY2030E internal draft model [ASSUMPTION].")

    add_heading(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E Base Case [ASSUMPTION])", level=2)
    assump_bullets = [
        "**Top-Line Build (+3.1% 5Y CAGR, FY25A–FY30E):** FY2026E net sales rise +5.0% to $12,278.7M—matching Q3 guidance (~5% incl. ~200 bps LesserEvil contribution)—before normalizing to +2.5%–2.8% annually through FY2030E ($13,650.1M). NA Confectionery grows +3.6% in FY26E (pricing-led) and +1.8%–2.1% thereafter as volume stabilizes; NA Salty Snacks expands +20.0% in FY26E (LesserEvil) and +6.0%–7.5% in FY27E–FY30E; International declines -1.0% in FY26E during portfolio rationalization before recovering to +2.0%–3.5%.",
        "**Gross Margin Normalization Path (33.5% FY25A -> 41.1% FY26E -> 43.5% FY30E):** FY2026E GAAP gross margin reflects 9M 2026 actuals (43.6% GAAP) plus conservative Q4 seasonal/no-MTM assumptions, yielding full-year GAAP EPS of $8.16 (squarely inside management's $8.00–$8.26 GAAP outlook) and Non-GAAP EPS of $8.62 (inside $8.58–$8.74). As $410.5M of derivative gains flow through and hedged cocoa resets toward ~$4,500–$5,200/MT (still nearly 2x 2022 levels), gross margin recovers gradually to 43.5% by FY2030E—in line with FY2024's 43.3% Non-GAAP margin.",
        "**SM&A Leverage, AAA Productivity & SBC Rigor:** SM&A expense is modeled at 21.4% of sales in FY2026E (incorporating stepped-up Q3/Q4 advertising +17% YoY and capability spend) before declining 120 bps to 20.2% by FY2030E as the $400M AAA savings run-rate matures. Stock-Based Compensation (~0.58% of sales; ~$71M–$79M/yr) remains strictly expensed inside GAAP SM&A, EBIT, EBITDA, and DCF UFCF.",
        "**Tax Rate, Capital Expenditures & Working Capital:** Effective tax rate anchors on 25.0% in FY2026E (exact guidance) and 24.0% in FY2027E–FY2030E. CapEx normalizes at 3.66%–3.80% of revenue ($449M FY26E matching ~$450M guidance; ~$478M–$505M in FY27E–FY30E). Working capital assumes steady DSO (24.5 days), improving DIO (69 -> 65 days as inflated cocoa inventory clears), and DPO (64.5 days). Cash dividends grow +3.5%–4.0% annually while share repurchases step from $450M (FY26E) to $650M (FY30E) under the June 2026 $500M authorization.",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    # Full Income Statement Table (FY22A..FY30E)
    is_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is[f"{c}5"].value for c in ann_cols]
    is_rows = [
        ["Net Sales"] + [fmt_curr(ws_is[f"{c}6"].value) for c in ann_cols],
        ["Cost of Sales"] + [fmt_curr(ws_is[f"{c}8"].value) for c in ann_cols],
        ["Gross Profit (US GAAP)"] + [fmt_curr(ws_is[f"{c}9"].value) for c in ann_cols],
        ["GAAP Gross Margin %"] + [fmt_pct(ws_is[f"{c}10"].value) for c in ann_cols],
        ["SM&A Expense (incl. SBC & D&A)"] + [fmt_curr(ws_is[f"{c}11"].value) for c in ann_cols],
        ["Business Realignment Costs"] + [fmt_curr(ws_is[f"{c}13"].value) for c in ann_cols],
        ["Operating Profit (GAAP EBIT)"] + [fmt_curr(ws_is[f"{c}14"].value) for c in ann_cols],
        ["GAAP EBIT Margin %"] + [fmt_pct(ws_is[f"{c}15"].value) for c in ann_cols],
        ["Interest Expense, net"] + [fmt_curr(ws_is[f"{c}16"].value) for c in ann_cols],
        ["Other (Income) Expense, net"] + [fmt_curr(ws_is[f"{c}17"].value) for c in ann_cols],
        ["Income Before Taxes (EBT)"] + [fmt_curr(ws_is[f"{c}18"].value) for c in ann_cols],
        ["Provision for Income Taxes"] + [fmt_curr(ws_is[f"{c}19"].value) for c in ann_cols],
        ["GAAP Net Income"] + [fmt_curr(ws_is[f"{c}21"].value) for c in ann_cols],
        ["Diluted Shares (M)"] + [f"{ws_is[f'{c}23'].value:.2f}" for c in ann_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_price(ws_is[f"{c}24"].value) for c in ann_cols],
        ["Memo: GAAP EBITDA ($M)"] + [fmt_curr(ws_is[f"{c}29"].value) for c in ann_cols],
        ["Memo: GAAP EBITDA Margin %"] + [fmt_pct(ws_is[f"{c}30"].value) for c in ann_cols],
        ["Memo: Non-GAAP Adj. EPS ($/sh)"] + [fmt_price(ws_is[f"{c}40"].value) for c in ann_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows, bold_rows={0, 2, 6, 12, 14, 15}, highlight_rows={12, 14}, font_size=7.2,
        title="Table 3 — Consolidated US GAAP Income Statement & Non-GAAP Memo (FY2022A–FY2030E, Base Case)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Income Statement tab); SEC 10-K/10-Q actuals & Base Case projections [ASSUMPTION].",
    )

    add_chart(doc, "chart_10_gross_margin_gaap_vs_nongaap.png", "Figure 7 — GAAP vs. Non-GAAP Gross Margin Reconciliation (FY2022A–FY2030E)", "HSY SEC Filings & HSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_and_ebitda_margins.png", "Figure 8 — GAAP EBITDA & EBIT Margin Recovery Trajectory (FY2022A–FY2030E)", "HSY SEC Filings & HSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_12_free_cash_flow_and_capex.png", "Figure 9 — Operating Cash Flow, Post-ERP CapEx Step-Down & Levered FCF (FY2022A–FY2030E)", "HSY SEC Filings & HSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_13_eps_and_dividend_growth.png", "Figure 10 — Diluted EPS Recovery & Common Dividend Per Share Trajectory (FY2022A–FY2030E)", "HSY SEC Filings & HSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_cycle.png", "Figure 15 — Working Capital Efficiency (DSO, DIO, DPO & Cash Conversion Cycle)", "HSY SEC Filings & HSY_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_profile.png", "Figure 16 — Senior Notes & Debentures Maturity Profile (as of Sep 27, 2026)", "HSY Q3 FY2026 Form 10-Q Note 4 (filed 2026-10-29).")

    add_heading(doc, "3.3 Bear / Base / Bull Scenario Analysis (Live Workbook Case 1 / 2 / 3 Toggle)", level=2)
    add_body_p(
        doc,
        "Our Excel model integrates a single workbook-wide `Case` selector (`Scenarios!C4`) toggling all three operating statements and DCF/Comps valuation simultaneously across **Bear (Case 1)**, **Base (Case 2)**, and **Bull (Case 3)** trajectories. Every scenario maintains exact Balance Sheet balance (`0.00` error) and positive excess cash above the $500M operational floor.",
    )
    sc_comp_hdrs = ["Scenario Metric (FY2026E–FY2030E)", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_comp_rows = [
        ["Scenario Probability Weight [ASSUMPTION]", "25%", "50%", "25%"],
        ["Cocoa Environment Assumption", "Re-spikes >$6,500/MT", "Stabilizes ~$4,500–$5,400/MT", "Normalizes <$4,000/MT"],
        ["FY2025A–FY2030E Net Sales CAGR", "+1.2%", "+3.1%", "+4.5%"],
        ["FY2030E Net Sales ($M)", "$12,426.7", "$13,650.1", "$14,588.9"],
        ["FY2030E GAAP Gross Margin (%)", "40.5%", "43.5%", "45.8%"],
        ["FY2030E GAAP EBITDA ($M) & Margin (%)", "$2,957.6 (23.8%)", "$3,726.5 (27.3%)", "$4,391.3 (30.1%)"],
        ["FY2026E / FY2027E GAAP Diluted EPS ($)", "$7.76 / $7.44", "$8.16 / $9.33", "$8.56 / $10.83"],
        ["Cumulative 5Y Levered FCF (FY26E–FY30E)", "$8,502.5M", "$10,867.8M", "$12,732.9M"],
        ["Terminal Growth (g) / Exit EV/EBITDA", "1.50% / 10.5x", "2.00% / 12.5x", "2.50% / 14.0x"],
        ["DCF Perpetuity / Exit / Comps ($/sh)", "$157.26 / $127.39 / $119.27", "$231.97 / $193.24 / $175.41", "$316.83 / $254.82 / $223.77"],
        ["Blended 12M Implied Share Price ($/sh)", "$140.30 (-23.2%)", "$208.15 (+13.9%)", "$278.06 (+52.1%)"],
    ]
    add_styled_table(
        doc, sc_comp_hdrs, sc_comp_rows, bold_rows={0, 5, 10}, highlight_rows={10}, font_size=8.2,
        title="Table 4 — Bear / Base / Bull Scenario Comparison (Verified via Live Case Toggle)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    )
    add_chart(doc, "chart_14_scenario_revenue_and_ebitda.png", "Figure 11 — Bear / Base / Bull Financial Scenario Fan (FY2025A–FY2030E)", "HSY_Financial_Model_2026-11-30.xlsx (Scenarios tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_heading(doc, "4.1 Weighted Average Cost of Capital (Gross-Cap WACC = 6.39%)", level=2)
    add_body_p(
        doc,
        "We derive Hershey's discount rate on a strict **gross-capitalization basis (`E + D + P`)** anchored to November 27, 2026 market closes. "
        "Using the 10-Year U.S. Treasury yield (`^TNX = 4.936%`), a 60-month empirical regression beta of `0.027` Blume-adjusted to **`0.351`** "
        "(`2/3 × 0.027 + 1/3 × 1.0`), and a `5.00%` U.S. Equity Risk Premium yields a CAPM Cost of Equity (`Ke`) of **`6.69%`**. "
        "For Debt (`$5,126.5M` carrying value per Q3 FY2026 10-Q, excluding ASC 842 operating lease liabilities), adding a `61.4 bps` Moody's A1 / S&P A investment-grade spread "
        "produces a `5.55%` pre-tax Cost of Debt (cross-checked against HSY's 5.10% Feb 2035 senior notes) and **`4.22%` after-tax Kd** at a `24.0%` marginal tax rate. "
        "Gross-cap weights of **87.79% Equity / 12.21% Debt / 0.00% Preferred** produce an authoritative **WACC of 6.39%**.",
    )
    wacc_hdrs = ["WACC Component", "Value", "Methodology / Primary Source"]
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX)", "4.936%", "Yahoo Finance ^TNX closing yield on 2026-11-27"],
        ["Raw 5Y Monthly Beta / Blume Beta", "0.027 / 0.351", "60-month OLS HSY vs. ^GSPC; Blume = (2/3)*Raw + 1/3"],
        ["Equity Risk Premium (ERP)", "5.00%", "Institutional U.S. ERP benchmark [ASSUMPTION]"],
        ["Cost of Equity (Ke)", "6.69%", "4.936% + 0.3513 x 5.00%"],
        ["Pre-Tax / After-Tax Cost of Debt (Kd)", "5.55% / 4.22%", "4.936% + 61.4 bps A1/A IG spread; 24.0% marginal tax rate"],
        ["Gross-Cap Weights (Equity / Debt / Pref)", "87.79% / 12.21% / 0.00%", "Market Cap $36,845.5M / Gross Debt $5,126.5M / Pref $0.0M"],
        ["Weighted Average Cost of Capital (WACC)", "6.39%", "Single authoritative discount rate linked to DCF tab"],
    ]
    add_styled_table(
        doc, wacc_hdrs, wacc_rows, bold_rows={3, 6}, highlight_rows={6}, font_size=8.2,
        title="Table 5 — Weighted Average Cost of Capital (WACC) Build (As of November 27, 2026)",
        source="HSY_Financial_Model_2026-11-30.xlsx (WACC tab), Yahoo Finance, Q3 FY2026 Form 10-Q.",
    )

    add_heading(doc, "4.2 Discounted Cash Flow Valuation (EOY Discounting: Perpetuity $231.97 | Exit Multiple $193.24)", level=2)
    add_body_p(
        doc,
        "Explicit 5-year Unlevered Free Cash Flows (`FY2026E–FY2030E`, with Stock-Based Compensation strictly expensed in EBIT) are linked live from our 3-statement model "
        "and discounted using End-of-Year (EOY) periods (`t = 1, 2, 3, 4, 5`) at **6.39% WACC**, generating **$9,232.4M** in explicit PV. "
        "Under **Perpetuity Growth (`g = 2.00%`, 50% weight)**, PV of Terminal Value is **$41,982.5M** (**82.0% of EV**), yielding **$51,214.9M EV → $46,765.1M Equity Value → $231.97/share** (+26.9%). "
        "Under **Exit Multiple (`12.5x` FY30E EBITDA `$3,726.5M`, 25% weight)**, PV of Terminal Value is **$34,174.5M**, yielding **$43,406.9M EV → $38,957.1M Equity Value → $193.24/share** (+5.7%). "
        "**TV Concentration Diagnostic Disclosure:** Perpetuity TV equals 82.0% of EV—above the 50%–70% mature-company diagnostic benchmark—solely because Hershey's ultra-low defensive beta drives a 6.39% WACC (`WACC - g = 4.39%`). "
        "We intentionally retain fundamental WACC and `g` rather than artificially tuning assumptions to suppress this diagnostic, balancing Perpetuity DCF (50%) with Exit Multiple DCF (25%) and Trading Comps (25%).",
    )

    # DCF UFCF & Bridge Table
    dcf_cols = ["D", "E", "F", "G", "H"]
    dcf_hdrs = ["DCF Explicit UFCF Build ($M)"] + [ws_dcf[f"{c}7"].value for c in dcf_cols]
    dcf_rows = [
        ["GAAP EBIT (SBC Expensed)"] + [fmt_curr(ws_dcf[f"{c}9"].value) for c in dcf_cols],
        ["Less: Cash Taxes on EBIT"] + [fmt_curr(ws_dcf[f"{c}11"].value) for c in dcf_cols],
        ["NOPAT"] + [fmt_curr(ws_dcf[f"{c}12"].value) for c in dcf_cols],
        ["Plus: D&A"] + [fmt_curr(ws_dcf[f"{c}13"].value) for c in dcf_cols],
        ["Less: CapEx"] + [fmt_curr(ws_dcf[f"{c}14"].value) for c in dcf_cols],
        ["Plus/(Less): Change in NWC"] + [fmt_curr(ws_dcf[f"{c}15"].value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_curr(ws_dcf[f"{c}16"].value) for c in dcf_cols],
        ["EOY Discount Factor (6.39% WACC)"] + [f"{ws_dcf[f'{c}20'].value:.4f}" for c in dcf_cols],
        ["Present Value of Explicit UFCF"] + [fmt_curr(ws_dcf[f"{c}21"].value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows, bold_rows={2, 6, 8}, highlight_rows={6, 8}, font_size=8.0,
        title="Table 6 — Base Case 5-Year Unlevered Free Cash Flow (UFCF) Build (EOY Discounting)",
        source="HSY_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION].",
    )

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — DCF Perpetuity 5x5 Sensitivity Heatmap ($/share; Base Center = $231.97)", "HSY_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT 5x5 sensitivity grid).")
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Base Case DCF Perpetuity Enterprise-to-Equity Value Bridge ($M & $/sh)", "HSY_Financial_Model_2026-11-30.xlsx (DCF & WACC tabs; 201.60M TSM diluted shares).")

    add_heading(doc, "4.3 Comparable Company Analysis (25% Weight -> $175.41/share)", level=2)
    add_body_p(
        doc,
        "We compare Hershey against **10 live global confectionery, snacking, and packaged food peers** (excluding delisted Kellanova `K` following its acquisition by Mars, Inc.). "
        "Hershey leads all 10 peers in LTM EBITDA margin (**25.2%** vs. **18.6% peer median** and 23.9% peer max) and outpaces the peer median on LTM revenue growth (+4.8% vs. -2.0%). "
        "Applying a **`12.5x` target multiple** (`10.5x` Low / `14.0x` High)—a +2.1x premium to the 10.4x peer median but below global leaders Mondelēz (14.6x) and Nestlé (17.0x) to reflect Hershey's 87.7% U.S. concentration and Trust voting control—to FY2027E EBITDA (`$3,184.9M`) implies **$175.41/share** (`$143.81–$199.11` range).",
    )

    # Full Comps Table (Peers + Blank + 5 Stats + HSY)
    c_hdrs = ["Company", "Ticker", "Mkt Cap ($M)", "EV ($M)", "LTM Rev ($M)", "Rev Gr %", "GM %", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    c_rows = []
    for r in list(range(6, 16)) + list(range(17, 22)) + [23]:
        is_stat = (17 <= r <= 21)
        c_rows.append([
            str(ws_comp[f"B{r}"].value),
            str(ws_comp[f"C{r}"].value),
            "—" if is_stat else f"{ws_comp[f'D{r}'].value:,.0f}",
            "—" if is_stat else f"{ws_comp[f'G{r}'].value:,.0f}",
            "—" if is_stat else f"{ws_comp[f'H{r}'].value:,.0f}",
            fmt_pct(ws_comp[f"I{r}"].value),
            fmt_pct(ws_comp[f"J{r}"].value),
            fmt_pct(ws_comp[f"L{r}"].value),
            f"{ws_comp[f'M{r}'].value:.1f}x",
            f"{ws_comp[f'N{r}'].value:.1f}x",
            f"{ws_comp[f'O{r}'].value:.1f}x",
        ])
    add_styled_table(
        doc, c_hdrs, c_rows, bold_rows={10, 11, 12, 13, 14, 15}, highlight_rows={12, 15}, font_size=7.0,
        title="Table 7 — Comparable Company Analysis: 10 Global Packaged Food & Snacking Peers + Quartiles",
        source="HSY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance (Nov 2026); Nestlé CHF converted @ 1.1983 CHF/USD.",
    )
    add_chart(doc, "chart_30_comps_multiple_vs_margin.png", "Figure 20 — Trading Comps Regression: LTM EV/EBITDA vs. EBITDA Margin", "HSY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 21 — Peer Trading Multiples Comparison (LTM EV/EBITDA & Forward P/E)", "HSY_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).")

    add_heading(doc, "4.4 Blended Valuation Reconciliation, Football Field & Catalysts", level=2)
    v_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Key Anchor"]
    v_rows = []
    for r in [20, 21, 22, 23, 24]:
        v_rows.append([
            str(ws_val[f"B{r}"].value),
            fmt_price(ws_val[f"C{r}"].value),
            fmt_price(ws_val[f"D{r}"].value),
            fmt_price(ws_val[f"E{r}"].value),
            fmt_pct(ws_val[f"F{r}"].value, 0),
            fmt_price(ws_val[f"G{r}"].value),
            str(ws_val[f"H{r}"].value),
        ])
    add_styled_table(
        doc, v_hdrs, v_rows, bold_rows={4}, highlight_rows={4}, font_size=7.8,
        title="Table 8 — Multi-Methodology Valuation Summary & 12-Month Target Price ($208.00 | Hold)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Precedent M&A assigned 0% weight due to 79.0% Hershey Trust voting control.",
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 22 — Valuation Football Field (50% DCF Perp / 25% DCF Exit / 25% Comps)", "HSY_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Market Close 2026-11-27).")
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 23 — Bear ($140.30), Base ($208.15), Bull ($278.06) & Prob-Weighted ($208.66) Valuation", "HSY_Financial_Model_2026-11-30.xlsx (Valuation Summary & Scenarios tabs).")

    add_body_p(
        doc,
        "**Key Catalysts (Next 12 Months):** (1) **Q4 FY2026 Earnings & Initial FY2027 Guidance (Early Feb 2027)** confirming FY27E gross margin >42% as $410.5M in unallocated derivative gains reclassify; "
        "(2) **NA Confectionery Volume Inflection (Q1–Q2 FY2027)** narrowing from -11% (Q3 26A) toward flat/-2% during Easter/spring merchandising; "
        "(3) **Appointment of Permanent President, U.S. Confection** closing the open commercial C-suite role; "
        "(4) **Salty Snacks Margin Recovery** back toward 16%–19% as *LesserEvil* scales nationally; and "
        "(5) **ICE Cocoa Futures Trajectory & Potential Tariff Refunds**, where sustained sub-$4,500/MT cocoa would trigger positive EPS revisions.",
    )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading(doc, "APPENDIX A: EXTENDED BALANCE SHEET & CASH FLOW MODEL TABLES", level=1)

    # Extended Balance Sheet (Cols C, D, E, F, G, H, I, J, K, L)
    all_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs[f"{c}5"].value for c in all_cols]
    bs_pick = [7, 8, 9, 11, 13, 14, 15, 19, 23, 26, 27, 28, 30, 33, 43, 44, 46]
    bs_rows = []
    bs_bold = set()
    bs_hl = set()
    for r in bs_pick:
        idx_r = len(bs_rows)
        if r in (11, 19, 28, 33, 43, 44, 46):
            bs_bold.add(idx_r)
        if r in (19, 44, 46):
            bs_hl.add(idx_r)
        bs_rows.append([str(ws_bs[f"B{r}"].value)] + [fmt_curr(ws_bs[f"{c}{r}"].value) for c in all_cols])
    add_styled_table(
        doc, bs_hdrs, bs_rows, bold_rows=bs_bold, highlight_rows=bs_hl, font_size=6.8,
        title="Table A1 — Consolidated Balance Sheet Summary (FY2022A–FY2030E; Balance Check = 0.00)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); SEC 10-K/10-Q actuals & Base Case projections [ASSUMPTION].",
    )

    # Extended Cash Flow Statement
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf[f"{c}5"].value for c in all_cols]
    cf_pick = [6, 7, 8, 16, 18, 19, 20, 22, 23, 24, 26, 28, 30, 32, 35]
    cf_rows = []
    cf_bold = set()
    cf_hl = set()
    for r in cf_pick:
        idx_r = len(cf_rows)
        if r in (16, 20, 26, 30, 32, 35):
            cf_bold.add(idx_r)
        if r in (16, 30, 32, 35):
            cf_hl.add(idx_r)
        cf_rows.append([str(ws_cf[f"B{r}"].value)] + [fmt_curr(ws_cf[f"{c}{r}"].value) for c in all_cols])
    add_styled_table(
        doc, cf_hdrs, cf_rows, bold_rows=cf_bold, highlight_rows=cf_hl, font_size=6.8,
        title="Table A2 — Consolidated Cash Flow Statement Summary (FY2022A–FY2030E; Cash Tie-Out = 0.00)",
        source="HSY_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); SEC 10-K/10-Q actuals & Base Case projections [ASSUMPTION].",
    )

    # Appendix B: Data Sources & References (Clickable External SEC & Market Hyperlinks)
    add_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_links = [
        ("The Hershey Company FY2025 Form 10-K (Filed February 17, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026008586/hsy-20251231.htm"),
        ("The Hershey Company FY2024 Form 10-K (Filed February 18, 2025)", "https://www.sec.gov/Archives/edgar/data/47111/000004711125000014/hsy-20241231.htm"),
        ("The Hershey Company Q3 FY2026 Form 10-Q (Ended Sep 27, 2026; Filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026068136/hsy-20260927.htm"),
        ("The Hershey Company Q2 FY2026 Form 10-Q (Filed July 30, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026050900/hsy-20260628.htm"),
        ("The Hershey Company Q1 FY2026 Form 10-Q (Filed April 30, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026028682/hsy-20260329.htm"),
        ("The Hershey Company 2026 Definitive Proxy Statement (DEF 14A; Filed March 25, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026021065/hsy-20260325.htm"),
        ("Form 8-K — Q3 FY2026 Earnings Release & Updated 2026 Outlook (Filed October 29, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026068046/hsy-20261029.htm"),
        ("Form 8-K — Q4 & FY2025 Earnings Release (Filed February 5, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026005604/hsy-20260205.htm"),
        ("Form 8-K — Appointment of Dave Hulays as SVP & CFO (Filed September 2, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026060131/hsy-20260902.htm"),
        ("Form 8-K — Appointment of Kirk Tanner as President & CEO (Filed July 8, 2025)", "https://www.sec.gov/Archives/edgar/data/47111/000004711125000095/hsy-20250706.htm"),
        ("Form 8-K — 2026 Investor Day Presentation & Reaffirmation (Filed March 31, 2026)", "https://www.sec.gov/Archives/edgar/data/47111/000162828026022272/hsy-20260331.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000047111)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000047111.json"),
        ("Yahoo Finance Market Data — HSY, ^GSPC, XLP, MDLZ, ^TNX, CC=F & Peer Multiples (As of 2026-11-27)", "https://finance.yahoo.com/quote/HSY/"),
    ]
    for label, url in sources_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9.0); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon for trading decisions.",
        "**Not Investment Advice:** This internal draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security. Any investment decision should be made only after independent verification and consultation with qualified financial, legal, and tax advisors.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumption Notice:** All historical financial metrics are sourced directly from The Hershey Company's primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A) and Yahoo Finance market close data as of November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout. Forward financial projections, scenario weights, market sizing (TAM/SAM), and valuation multiples represent illustrative analyst estimates tagged [ASSUMPTION] subject to human review. Any unavailable or unverified data point is tagged [UNSOURCED]. Stock-Based Compensation (SBC) is treated strictly as a real economic expense in GAAP EBIT and DCF UFCF.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%.",
    ]
    for disc in disclaimers:
        add_body_p(doc, disc, font_size=8.6, space_after=4.5)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Lead Analyst Sign-Off", "Supervisory Analyst Review", "Draft Date"]):
        cell = sign_tbl.cell(0, j)
        shade_cell(cell, LT_BLUE_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"]):
        cell = sign_tbl.cell(1, j)
        set_cell_margins(cell, top=45, bottom=45, left=60, right=60)
        p = cell.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX report -> {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
