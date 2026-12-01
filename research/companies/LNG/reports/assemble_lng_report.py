#!/usr/bin/env python3
"""
Task 5 Institutional Report Assembler — Cheniere Energy, Inc. (NYSE: LNG)
Builds research/companies/LNG/reports/LNG_Initiation_Report_2026-11-30.docx
programmatically via python-docx + openpyxl (data_only=True on recalculated workbook),
embedding all 20 300-DPI charts, live-extracted Excel tables, Task 1 & Task 3 prose
(parsed cleanly with zero raw markdown tokens), clickable SEC hyperlinks, and
mandatory Disclosures & Important Disclaimers appendix.
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("research/companies/LNG")
MODEL_PATH = ROOT / "models/LNG_Financial_Model_2026-11-30.xlsx"
RES_MD_PATH = ROOT / "reports/LNG_Research_Document_2026-11-30.md"
VAL_MD_PATH = ROOT / "reports/LNG_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/LNG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
LIGHT_HEX = "F2F2F2"
HL_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color: str) -> None:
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


def set_table_borders(table, color="BFBFBF") -> None:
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


def add_rich_runs(p, text: str, font_size: float = 9.5, default_color=DARK_RGB) -> None:
    """Parse **bold**, *italic*, `code`, and [text](url) markdown cleanly into native Word runs (ZERO raw markdown tokens!)."""
    # First strip any stray backticks around numbers/tickers cleanly
    text = text.replace("`", "")
    # Split markdown links [label](url) first
    link_pat = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)")
    pos = 0
    for m in link_pat.finditer(text):
        if m.start() > pos:
            _emit_styled_segment(p, text[pos:m.start()], font_size, default_color)
        add_hyperlink(p, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _emit_styled_segment(p, text[pos:], font_size, default_color)


def _emit_styled_segment(p, seg: str, font_size: float, default_color) -> None:
    # Tokenize **bold** and *italic*
    token_pat = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_pat.finditer(seg):
        if m.start() > pos:
            r = p.add_run(seg[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color
        pos = m.end()
    if pos < len(seg):
        r = p.add_run(seg[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_heading_bar(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = doc.styles["Heading 1"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        # Add bottom border accent under H1
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, symbol: str = "• ", font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.bold = True
    rs.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     highlight_rows: set[int] | None = None, font_size: float = 8.0,
                     col_widths: list[float] | None = None) -> None:
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB
    # Body rows
    hl = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in hl
        bg = HL_HEX if is_hl else (LIGHT_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hl or str(val).startswith("**")
            r.font.color.rgb = DARK_RGB
    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(9.2)
    rc.bold = True
    rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(1.5)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(5)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.8)
    rs.italic = True
    rs.font.color.rgb = GREY_RGB


def emit_markdown_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, bullets, and tables into native Word elements with zero raw markdown tokens."""
    hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip() or line.strip() == "---":
            i += 1
            continue
        # Skip markdown tables (parse whole block cleanly!)
        if line.strip().startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "") for c in tbl_lines[0].strip("|").split("|")]
            body_rows = []
            hl_idx = set()
            for row_idx, tl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if len(cells) == len(headers):
                    if any(cells[0].startswith("**") or "Total" in cells[0] or "Median" in cells[0] or "Blended" in cells[0] or "Cheniere Energy" in cells[0] for _ in [0]):
                        hl_idx.add(len(body_rows))
                    body_rows.append(cells)
            if body_rows:
                add_styled_table(doc, headers, body_rows, highlight_rows=hl_idx, font_size=7.6)
            continue

        if line.startswith("### "):
            title = line[4:].strip()
            add_heading_bar(doc, title, level=2)
            for key, (cf, cap, src) in hooks.items():
                if key.lower() in title.lower():
                    add_chart(doc, cf, cap, src)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_heading_bar(doc, title, level=1)
            i += 1
            continue
        if re.match(r"^(\-|\*)\s+", line.strip()):
            add_bullet_p(doc, re.sub(r"^(\-|\*)\s+", "", line.strip()))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line.strip()):
            num_m = re.match(r"^(\d+\.\s+)(.*)", line.strip())
            add_bullet_p(doc, num_m.group(2), symbol=num_m.group(1))
            i += 1
            continue
        # Regular paragraph (skip H1 title lines)
        if not line.startswith("# "):
            add_body_p(doc, line.strip())
        i += 1


def fmt_num(val, dec: int = 0) -> str:
    if val is None or isinstance(val, str):
        return str(val or "—")
    v = float(val)
    if dec == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{dec}f})" if v < 0 else f"{v:,.{dec}f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    cur_px = float(ws_val["C6"].value)
    tgt_px = float(ws_val["C7"].value)
    raw_pt = float(ws_val["F25"].value)
    imp_ret = float(ws_val["C8"].value) * 100
    tot_ret = float(ws_val["G7"].value) * 100
    rating = str(ws_val["C5"].value)
    mcap = float(ws_val["C11"].value)
    ev = float(ws_val["C16"].value)
    wacc = float(ws_w["C28"].value) * 100
    tg = float(ws_dcf["C17"].value) * 100

    doc = Document()
    # Configure margins (0.65" L/R, 0.55" T/B -> 7.2" usable width, ultra-clean dense institutional layout!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = False

        # Running Header (subtle institutional line)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("CHENIERE ENERGY, INC. (NYSE: LNG)  |  INITIATING COVERAGE  |  2026-11-30  |  DRAFT")
        rh.font.name = "Calibri"
        rh.font.size = Pt(7.5)
        rh.font.color.rgb = GREY_RGB

        # Running Footer (MANDATORY DRAFT NOTICE + Page X of Y)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.5)
        rf1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(7.5)
        rf2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.5)
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, RED_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.bold = True
    br.font.color.rgb = WHITE_RGB

    # Masthead Table (Left: Title/Ticker/Date | Right: Rating / PT Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    c_left.width = Inches(4.8)
    c_right.width = Inches(2.4)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, SUBHDR_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=60, bottom=60, left=80, right=80)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.5)
    r1.bold = True
    r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Cheniere Energy, Inc. (NYSE: LNG)\n")
    r2.font.name = "Calibri"
    r2.font.size = Pt(16)
    r2.bold = True
    r2.font.color.rgb = WHITE_RGB
    r3 = pl.add_run("Energy — US LNG Liquefaction & Export Infrastructure  |  SEC CIK: 0000003570\nReport Date: 2026-11-30  |  Market Close: 2026-11-27  |  [ANALYST NAME — REVIEW REQUIRED]")
    r3.font.name = "Calibri"
    r3.font.size = Pt(8.0)
    r3.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_before = Pt(0)
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {rating}\n")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(14)
    rr1.bold = True
    rr1.font.color.rgb = NAVY_RGB
    rr2 = pr.add_run(f"12M Price Target: ${tgt_px:.2f}\n")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(11.5)
    rr2.bold = True
    rr2.font.color.rgb = DARK_RGB
    rr3 = pr.add_run(f"Current Price: ${cur_px:.2f}\nImplied Price Return: {imp_ret:+.1f}%\nTotal Return (incl. 0.8% Div): {tot_ret:+.1f}%")
    rr3.font.name = "Calibri"
    rr3.font.size = Pt(8.5)
    rr3.font.color.rgb = DARK_RGB

    # Key Market & Valuation Strip (2 rows × 6 cols)
    k_tbl = doc.add_table(rows=2, cols=6)
    k_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(k_tbl)
    k_items = [
        ("52-Week Range", "$186.20 – $330.73"),
        ("Market Cap (Dil.)", f"${mcap/1000:.1f}B"),
        ("Enterprise Value*", f"${ev/1000:.1f}B"),
        ("EV / LTM Adj. EBITDA", f"{float(ws_val['C17'].value):.1f}x"),
        ("EV / FY27E EBITDA", f"{float(ws_val['G17'].value):.1f}x"),
        ("WACC / Term. g", f"{wacc:.2f}% / {tg:.2f}%"),
    ]
    for j, (kl, kv) in enumerate(k_items):
        c0, c1 = k_tbl.cell(0, j), k_tbl.cell(1, j)
        set_cell_shading(c0, LIGHT_HEX)
        set_cell_shading(c1, "FFFFFF")
        set_cell_margins(c0, top=25, bottom=25, left=35, right=35)
        set_cell_margins(c1, top=25, bottom=25, left=35, right=35)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        rk0 = p0.add_run(kl)
        rk0.font.name = "Calibri"
        rk0.font.size = Pt(7.5)
        rk0.bold = True
        rk0.font.color.rgb = GREY_RGB
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        rk1 = p1.add_run(kv)
        rk1.font.name = "Calibri"
        rk1.font.size = Pt(8.8)
        rk1.bold = True
        rk1.font.color.rgb = NAVY_RGB

    # Headline Investment Thesis Callout + 4 Quantified Square Bullets
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(5)
    p_hl.paragraph_format.space_after = Pt(3)
    rh_t = p_hl.add_run("Premier US LNG Compounder Executing Flawlessly, Priced Near Fair Value Ahead of 2027–28 Supply Wave")
    rh_t.font.name = "Calibri"
    rh_t.font.size = Pt(10.5)
    rh_t.bold = True
    rh_t.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiate at HOLD with $321.00 12M Price Target (+5.2% price / +6.1% total return):** Following a +58.4% YTD rally to $305.04, Cheniere's Market-Value-NCI Enterprise Value ($99.6B, properly deducting $14.9B for 51.4% non-Cheniere CQP units vs. $5.4B book NCI) trades at 12.3x LTM and 12.0x FY2027E Normalized Adjusted EBITDA — right in line with the 8-peer median (12.1x). Our 60% DCF ($329.91), 40% Comps ($306.64), and SOTP ($325.04) lenses converge tightly around $321.00.",
        "**Ahead-of-Schedule Stage 3 Completion Lifts Capacity to ~56 mtpa & Drives FY26E Guidance to $9.0B:** Substantial completion of Midscale Train 7 in August 2026 expanded operating capacity >20%, enabling two FY2026 EBITDA guidance raises to $8.75B–$9.25B (model: $8,985M) and Distributable Cash Flow to $6.05B–$6.55B alongside a 12.6% dividend hike to $2.50/sh annualized.",
        "**90% Contracted Fixed-Fee Floor Cushions 2027–2028 Global LNG Supply Wave:** With 150–180 mtpa of rival U.S. and Qatari LNG entering service through 2029, we project CMI open-cargo spot spread normalization moderating Consolidated Adjusted EBITDA to $8.30B (FY27E) and $8.27B (FY28E), before brownfield CCL Midscale Trains 8 & 9 (~5 mtpa, 58.6% complete, 2H 2028) and SPL Expansion Phase 1 (>6 mtpa, FERC Final EIS Sep 2026) re-accelerate EBITDA to $9.71B by FY30E.",
        "**Self-Funded FCF Inflection & $10B Buyback Engine:** As expansion CapEx tapers from $3.40B (FY26E) to $1.45B (FY30E), Consolidated FCF climbs from $4.18B to $6.29B, funding $11.9B of cumulative FY26E–FY30E buybacks (shrinking diluted shares from 204.8M to 185.4M) while cutting Net Debt/EBITDA from 2.75x to 1.81x.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■ ", font_size=8.3, space_after=2.2)

    # Compact Figure 1 Stock Chart on Page 1 (4.55" width ensures 100% single-page tear sheet!)
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(1)
    p_f1.paragraph_format.space_after = Pt(1)
    p_f1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.20))

    # Compact Page 1 Financial Summary Table (FY2023A–FY2028E)
    p1_cols = [3, 4, 5, 7, 8, 9]
    p1_hdr = ["Financial Summary ($M, ex-EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenues (GAAP)"] + [fmt_num(ws_is.cell(5, c).value) for c in p1_cols],
        ["Consolidated Adj. EBITDA (Non-GAAP)"] + [fmt_num(ws_is.cell(40, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_num(ws_is.cell(16, c).value) for c in p1_cols],
        ["Net Income to Cheniere (GAAP)"] + [fmt_num(ws_is.cell(28, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${float(ws_is.cell(33, c).value):.2f}" for c in p1_cols],
        ["Consolidated FCF (CFO - CapEx)"] + [fmt_num(ws_cf.cell(35, c).value) for c in p1_cols],
        ["Net Debt / Adj. EBITDA (x)"] + [f"{float(ws_bs.cell(49, c).value):.2f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdr, p1_rows, highlight_rows={1, 4, 5}, font_size=7.4, col_widths=[2.4, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8])

    p_fn = doc.add_paragraph()
    p_fn.paragraph_format.space_before = Pt(0)
    p_fn.paragraph_format.space_after = Pt(0)
    rfn = p_fn.add_run("*EV ($99.6B) includes Market-Value CQP NCI ($14,903M = 248.8M units × $59.90) vs. Book NCI ($5,415M). SBC remains expensed in EBIT & DCF UFCF. Source: SEC 10-K/10-Q, Yahoo Finance (2026-11-27), Analyst Model [ASSUMPTION].")
    rfn.font.name = "Calibri"
    rfn.font.size = Pt(7.0)
    rfn.italic = True
    rfn.font.color.rgb = GREY_RGB

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    add_body_p(doc, "Executive Navigation: This initiating coverage report integrates primary SEC EDGAR disclosures (FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, 2026 DEF 14A, and October–November 2026 Form 8-Ks), a fully integrated 9-tab live-formula financial and DCF model (LNG_Financial_Model_2026-11-30.xlsx), 8-peer US LNG and natural gas midstream trading comparables, a proportionate Sum-of-the-Parts (SOTP) cross-check reconciling Cheniere Energy Partners (CQP) non-controlling interest, and 20 institutional 300-DPI charts.", font_size=9.0)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "SECTION 1: INVESTMENT THESIS, KEY PILLARS & CATALYSTS", level=1)
    add_body_p(doc, "We initiate coverage of Cheniere Energy, Inc. (NYSE: LNG) with a **HOLD** rating and a **12-month Price Target of $321.00** (blended unrounded $320.60), implying **+5.2% price appreciation** and **+6.1% total return** inclusive of Cheniere's $2.50/share annualized dividend. Following an extraordinary operational year — highlighted by the ahead-of-schedule August 2026 completion of CCL Stage 3, Cheniere's 5,000th exported cargo, two upward FY2026 EBITDA guidance revisions to $8.75B–$9.25B, an S&P credit upgrade of Corpus Christi Holdings to A-, and a +58.4% YTD share-price rally to $305.04 — we view the stock's current risk/reward as evenly balanced entering the 2027–2028 global LNG supply wave.")
    add_body_p(doc, "Our analytical work centers on four institutional pillars that differentiate Cheniere from both U.S. pure-play LNG rivals (Venture Global, NextDecade, New Fortress Energy) and domestic natural gas midstream peers (Williams, Kinder Morgan, Targa Resources, Enterprise Products):")
    add_bullet_p(doc, "**Pillar 1 — Unmatched Contracted Cash Flow Durability (~90% Fixed-Fee SPA Floor):** Through long-term 15–22 year take-or-pay SPAs (~15 years weighted average remaining life), Cheniere passes through 115% of Henry Hub natural gas costs plus a fixed CPI-escalated liquefaction fee owed regardless of cargo lifting. Even under sharp 2027–2028 spot spread normalization on CMI's ~10% open volume, Consolidated Adjusted EBITDA holds a resilient ~$8.27B–$8.30B floor before expanding to $9.71B by FY2030E.")
    add_bullet_p(doc, "**Pillar 2 — Industry-Best Brownfield Execution & Visible Growth Runway (56 → 61 → 67+ mtpa):** Sixteen consecutive trains built on budget and ahead of schedule with Bechtel under lump-sum turnkey EPC contracts give Cheniere a 25%–35% unit CapEx advantage over greenfield competitors. CCL Midscale Trains 8 & 9 (~5 mtpa, 58.6% complete at Q3 2026) reach substantial completion in 2H 2028, while SPL Expansion Phase 1 (>6 mtpa) holds a September 2026 FERC Final EIS, Bechtel EPC, ~50% term-loan commitments, and anchor 4 mtpa QatarEnergy SPA support.")
    add_bullet_p(doc, "**Pillar 3 — Disciplined FCF Harvest & Aggressive Per-Share Compounding:** With sustaining maintenance CapEx of just ~$200M–$250M/year and expansion CapEx stepping down from $3.40B (FY26E) to $1.45B (FY30E), Consolidated Free Cash Flow inflects from $4.18B (FY26E) to $6.29B (FY30E). Combined with $8.4B remaining on Cheniere's $10B 2026–2030 buyback authorization, we model $11.9B of cumulative FY26E–FY30E share repurchases reducing diluted share count by ~11% (208.0M to 185.4M) alongside ~10% annual dividend growth.")
    add_bullet_p(doc, "**Pillar 4 — Rigorous Market-Value CQP NCI Treatment Explains Fair Valuation at $305:** Because Cheniere consolidates 100% of CQP's EBITDA and debt while owning 48.6% of CQP's LP units, deducting GAAP Book NCI ($5,415M) rather than the true Market Value of non-Cheniere CQP units ($14,903M = 248.80M units × $59.90) falsely inflates LNG fair value by +$46.33/share. On a proper Market-Value NCI basis, LNG trades at 12.3x LTM and 12.0x FY2027E Normalized Adjusted EBITDA — fairly valued relative to the 12.1x 8-peer median and our $325.04 proportionate SOTP cross-check.")

    add_heading_bar(doc, "Key Catalysts & Rating Change Triggers", level=2)
    cat_hdr = ["Timeline", "Catalyst / Milestone", "Analytical Significance & Rating Sensitivity"]
    cat_rows = [
        ["Late Feb 2027", "FY2026 10-K & Initial FY2027 EBITDA / DCF Guidance", "First management read on 2027 CMI spot margins across full-year 56 mtpa capacity"],
        ["1H–2H 2027", "FERC Final Order, DOE Non-FTA & SPL Exp Ph1 FID", "Sanctions >6 mtpa brownfield Train 7 following Sep 2026 Final EIS & 50% term loan"],
        ["Ongoing 2027", "Incremental 20-Year SPAs for SPL/CCL Expansions", "Follows Oct 2026 4 mtpa QatarEnergy & Sep 2026 0.8 mtpa Petrobras SPAs"],
        ["2027–2028", "Global LNG Supply Wave (Qatar NFE, US Rivals)", "Key stress test for CMI open margins; pullback <$275 creates attractive BUY entry"],
        ["2H 2028", "Substantial Completion of CCL Midscale Trains 8 & 9", "Adds ~5 mtpa 100%-owned capacity (total ~61 mtpa), driving FY29E EBITDA >$9.0B"],
    ]
    add_styled_table(doc, cat_hdr, cat_rows, font_size=8.0, col_widths=[1.1, 2.5, 3.6])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "SECTION 2: COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & RISKS", level=1)

    res_md = RES_MD_PATH.read_text(encoding="utf-8")
    # Strip header & TOC up to "## 1. COMPANY OVERVIEW" and cut off "## 10. DATA SOURCES" (placed in Appendix B!)
    start_idx = res_md.find("## 1. COMPANY OVERVIEW")
    end_idx = res_md.find("## 10. DATA SOURCES")
    company_101_md = res_md[start_idx:end_idx].strip()

    company_chart_hooks = {
        "Operating Footprint": ("chart_05_liquefaction_capacity_roadmap.png", "Figure 5 — Cheniere Liquefaction Capacity Buildout & Permitting Runway (mtpa)", "Q3 2026 Earnings Release (Form 8-K, 2026-10-29)."),
        "Revenue Stream Architecture": ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Core Revenue by Contract Stream (Stacked Area, FY2022A–FY2030E)", "FY2023–FY2025 10-Ks, Q3 2026 10-Q, Revenue Model tab [ASSUMPTION]."),
        "Customer Concentration": ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Counterparty Geography (10-K Note 20, FY2023A–FY2030E)", "FY2025 Form 10-K Note 20; FY2026E–FY2030E projected [ASSUMPTION]."),
        "Global LNG Total Addressable Market": ("chart_15_global_lng_market_supply_demand.png", "Figure 15 — Global LNG Market Growth (TAM) & Cheniere Supply Footprint (2020–2040E)", "Shell LNG Outlook / IEA consensus; Cheniere capacity per Q3 2026 8-K & analyst phasing [ASSUMPTION]."),
    }
    emit_markdown_section(doc, company_101_md, chart_hooks=company_chart_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading_bar(doc, "3.1 Historical Financial Performance & Accounting Normalization (FY2022A–LTM Q3 2026A)", level=2)
    add_body_p(doc, "Cheniere's historical financials showcase extraordinary cash generation alongside dramatic GAAP revenue and earnings swings driven by two non-structural forces: (1) Henry Hub natural gas price pass-throughs inflating or deflating top-line revenue without changing fixed-fee liquefaction dollar margins, and (2) non-cash ASC 815 mark-to-market fair value gains and losses on long-term IPM gas-purchase derivatives. In FY2022A, peak European energy crisis pricing drove $33,428M in GAAP revenues and $11,564M in Consolidated Adjusted EBITDA, yet GAAP Operating Income was only $4,559M due to $6,531M of non-cash derivative losses. Conversely, in FY2023A, $7,780M of non-cash derivative gains inflated GAAP Operating Income to $15,489M ($40.73 diluted EPS) even as Consolidated Adjusted EBITDA normalized to $8,771M.")
    add_body_p(doc, "In FY2025A, early ramp-up of CCL Stage 3 Trains 1–4 lifted recognized LNG volumes to 2,438 TBtu (670 cargoes) and expanded Consolidated Adjusted EBITDA by +12.8% YoY to $6,943M ($5,290M Cheniere Distributable Cash Flow). Through 9M 2026A (LTM Q3 2026A revenues $23,223M; Adjusted EBITDA $8,084M; 744 cargoes), completion of Stage 3 Train 7 in August 2026 and wide international CMI margins accelerated operating momentum. Critically, Cheniere's June 2026 NPNS accounting election across ~73% of fixed IPM volumes froze fair value balances onto the Balance Sheet ($2,178M Deferred NPNS Assets; $1,865M Deferred NPNS Liabilities), permanently eliminating most non-cash derivative earnings noise from FY2027E onward.")

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated GAAP Revenue & YoY Growth (FY2022A–FY2030E)", "FY2023–FY2025 Form 10-Ks, Q3 2026 Form 10-Q, Analyst Base Case Model [ASSUMPTION].")
    add_chart(doc, "chart_06_lng_volumes_and_cargoes.png", "Figure 6 — LNG Volumes Recognized (TBtu) & Exported Cargoes (FY2022A–FY2030E)", "FY2023–FY2025 10-Ks, Q3 2026 8-K, Revenue Model tab [ASSUMPTION].")

    add_heading_bar(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(doc, "Our 5-year Base Case projections anchor FY2026E directly to 9M 2026A actuals and management's raised October 29, 2026 guidance ($8.75B–$9.25B Consolidated Adjusted EBITDA; model: $8,985M), then honestly model cyclical CMI spot-spread normalization during the 2027–2028 global LNG supply wave followed by visible brownfield volume expansion:")
    add_bullet_p(doc, "**Capacity & Volume Ramp:** Year-end operating capacity expands from 56.0 mtpa (FY26E–FY27E) to 58.5 mtpa (FY28E, 2H 2028 startup of CCL Midscale Trains 8 & 9), 61.0 mtpa (FY29E full-year run-rate), and 63.0 mtpa (FY30E initial SPL Expansion Phase 1 commissioning). Total recognized LNG volumes grow from 2,820 TBtu (775 cargoes) in FY26E to 3,325 TBtu (913 cargoes) by FY30E (+4.2% CAGR).")
    add_bullet_p(doc, "**Realized Pricing & Margin Structure:** Long-Term SPA realized pricing averages $7.45–$7.75/MMBtu (reflecting ~$3.75–$4.00/MMBtu Henry Hub pass-through plus ~$2.95–$3.15 fixed fee). CMI short-term/spot pricing moderates from $14.10/MMBtu in FY26E to $11.40/MMBtu (FY27E) and $10.90/MMBtu (FY28E) during peak global supply additions before recovering to $11.80/MMBtu by FY30E. Cost of Sales ex-MtM averages 55.6%–56.8% of core revenue (aligned with LTM Q3 2026A 57.0%), O&M 8.8%–9.3%, and SG&A 1.8%–1.9% (including $225M–$250M annual SBC strictly expensed in GAAP EBIT and DCF UFCF).")
    add_bullet_p(doc, "**Tax, CapEx & Capital Allocation:** Consolidated effective tax rate normalizes at 17.5% on GAAP EBT (18.5% on unlevered Normalized EBIT in DCF, reflecting CQP's 51.4% pass-through partnership structure). Total CapEx steps down from $3,400M (FY26E) and $2,800M (FY27E) to $1,950M (FY29E) and $1,450M (FY30E — covering $250M maintenance plus $1,200M ongoing brownfield reinvestment). Free cash flow funds $11.9B of FY26E–FY30E share repurchases, ~10% annual dividend growth ($2.29 to $3.39/sh), and $300M/year net debt paydown FY27E–FY30E.")

    add_chart(doc, "chart_07_realized_lng_pricing_spread.png", "Figure 7 — Realized Long-Term SPA vs. CMI Spot LNG Pricing ($/MMBtu)", "10-K/10-Q LNG disaggregation; FY2026E–FY2030E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_08_gaap_vs_adjusted_ebitda.png", "Figure 8 — GAAP EBITDA vs. Consolidated Adjusted EBITDA & NPNS Convergence", "FY2023–FY2025 10-Ks, Q4 22–25 & Q3 26 8-Ks, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_ebitda_and_operating_margins.png", "Figure 9 — Adjusted EBITDA Margin & Normalized Operating Margin (FY2022A–FY2030E)", "Income Statement tab (ex-non-cash derivative MtM; SBC expensed) [ASSUMPTION].")

    # Full Consolidated Income Statement Table (Extracted Live from Excel!)
    add_heading_bar(doc, "3.3 Consolidated Income Statement (FY2022A–FY2030E)", level=2)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdr = ["Income Statement ($M, ex-EPS)"] + [ws_is.cell(4, c).value.replace("FY20", "'").replace("LTM Q3 26A", "LTM") for c in is_cols]
    is_rows = [
        ["Total Revenues (GAAP)"] + [fmt_num(ws_is.cell(5, c).value) for c in is_cols],
        ["Cost of Sales (GAAP, ex-O&M/D&A)"] + [fmt_num(ws_is.cell(10, c).value) for c in is_cols],
        ["Operating & Maintenance (O&M)"] + [fmt_num(ws_is.cell(11, c).value) for c in is_cols],
        ["SG&A Expense (incl. SBC)"] + [fmt_num(ws_is.cell(12, c).value) for c in is_cols],
        ["D&A Expense"] + [fmt_num(ws_is.cell(13, c).value) for c in is_cols],
        ["Operating Income / EBIT (GAAP)"] + [fmt_num(ws_is.cell(16, c).value) for c in is_cols],
        ["Interest Expense, Net"] + [fmt_num(ws_is.cell(19, c).value) for c in is_cols],
        ["Income Tax Provision"] + [fmt_num(ws_is.cell(24, c).value) for c in is_cols],
        ["Consolidated Net Income"] + [fmt_num(ws_is.cell(26, c).value) for c in is_cols],
        ["Less: Net Income to NCI (CQP)"] + [fmt_num(ws_is.cell(27, c).value) for c in is_cols],
        ["Net Income to Cheniere (GAAP)"] + [fmt_num(ws_is.cell(28, c).value) for c in is_cols],
        ["Diluted Shares (M)"] + [f"{float(ws_is.cell(32, c).value):.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${float(ws_is.cell(33, c).value):.2f}" for c in is_cols],
        ["Consolidated Adjusted EBITDA"] + [fmt_num(ws_is.cell(40, c).value) for c in is_cols],
        ["Memo: Share-Based Comp (Expensed)"] + [fmt_num(ws_is.cell(38, c).value) for c in is_cols],
        ["Memo: Cheniere Dist. Cash Flow"] + [fmt_num(ws_is.cell(43, c).value) for c in is_cols],
    ]
    add_styled_table(doc, is_hdr, is_rows, highlight_rows={0, 5, 10, 12, 13}, font_size=6.8)
    add_chart(doc, "chart_10_net_income_and_diluted_eps.png", "Figure 10 — GAAP Net Income Attributable to Cheniere & Diluted EPS (FY2022A–FY2030E)", "Income Statement tab [ASSUMPTION].")

    # Cash Flow & Capital Allocation Section + Table
    add_heading_bar(doc, "3.4 Cash Flow Harvest, Capital Allocation & Balance Sheet Strength", level=2)
    add_body_p(doc, "Cheniere's balance sheet and cash flow profile have undergone a structural upgrade since 2021. Gross consolidated debt declined from $29.6B (YE2021) to $23.9B (Q3 2026), lifting CCH to an A- credit rating (S&P, October 2026) and enabling Cheniere to price $1.2B of 5.800% Senior Notes due 2037 in November 2026 at a tight +95 bps spread over 10-year Treasuries. With $8.08B of available liquidity ($1.66B unrestricted cash, $393M restricted cash, and $6.02B undrawn credit facilities), Cheniere can comfortably self-fund remaining CCL Trains 8 & 9 equity CapEx, execute $2.2B–$2.6B/year in opportunistic share buybacks, grow its common dividend ~10% annually, and organically deleverage from 2.75x Net Debt/Adjusted EBITDA (LTM Q3 2026A) to 1.81x by FY2030E.")

    cf_hdr = ["Cash Flow & Credit ($M)"] + [ws_cf.cell(4, c).value.replace("FY20", "'").replace("LTM Q3 26A", "LTM") for c in is_cols]
    cf_rows = [
        ["Cash Flow from Operations (CFO)"] + [fmt_num(ws_cf.cell(13, c).value) for c in is_cols],
        ["Total Capital Expenditures"] + [fmt_num(ws_cf.cell(18, c).value) for c in is_cols],
        ["Consolidated Free Cash Flow"] + [fmt_num(ws_cf.cell(35, c).value) for c in is_cols],
        ["Distributions to CQP NCI"] + [fmt_num(ws_cf.cell(24, c).value) for c in is_cols],
        ["Common Share Repurchases"] + [fmt_num(ws_cf.cell(25, c).value) for c in is_cols],
        ["Common Stock Dividends Paid"] + [fmt_num(ws_cf.cell(26, c).value) for c in is_cols],
        ["Ending Unrestricted Cash"] + [fmt_num(ws_bs.cell(6, c).value) for c in is_cols],
        ["Total Consolidated Gross Debt"] + [fmt_num(ws_bs.cell(47, c).value) for c in is_cols],
        ["Consolidated Net Debt"] + [fmt_num(ws_bs.cell(48, c).value) for c in is_cols],
        ["Net Debt / Adj. EBITDA (x)"] + [f"{float(ws_bs.cell(49, c).value):.2f}x" for c in is_cols],
    ]
    add_styled_table(doc, cf_hdr, cf_rows, highlight_rows={0, 2, 8, 9}, font_size=6.8)
    add_chart(doc, "chart_11_cfo_capex_and_fcf_harvest.png", "Figure 11 — Operating Cash Flow, CapEx Breakdown & FCF Harvest (FY2022A–FY2030E)", "Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_allocation_shareholder_returns.png", "Figure 12 — Shareholder Capital Return & Share Count Shrinkage (FY2022A–FY2030E)", "Cash Flow & Income Statement tabs [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_and_leverage.png", "Figure 13 — Investment-Grade Debt Maturity Profile & Deleveraging Trajectory", "Q3 2026 10-Q Note 10, Nov 2026 8-K, Balance Sheet tab [ASSUMPTION].")

    # Scenario Analysis Section
    add_heading_bar(doc, "3.5 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our single workbook Case toggle (Scenarios!C5: 1=Bear, 2=Base, 3=Bull) dynamically stress-tests liquefaction capacity timing, CMI spot spreads, feedstock/operating cost ratios, expansion CapEx, share repurchases, and terminal assumptions across all 9 model tabs with zero balance-sheet or cash-flow breaks:")
    sc_hdr = ["Scenario (Probability)", "FY27E EBITDA", "FY30E EBITDA", "5Y Cum. FCF", "Term. g", "DCF Perp", "Blended Value", "vs. $305.04"]
    sc_rows = [
        ["Bear Case (20%)", "$7,019M", "$7,703M", "$16,195M", "2.00%", "$156.50", "$186.50", "-38.9%"],
        ["Base Case (60%)", "$8,296M", "$9,712M", "$23,424M", "2.50%", "$329.91", "$320.60", "+5.1%"],
        ["Bull Case (20%)", "$9,401M", "$11,823M", "$28,870M", "3.00%", "$499.22", "$448.18", "+46.9%"],
        ["Prob.-Weighted EV", "—", "—", "—", "—", "—", "$319.30", "+4.7%"],
    ]
    add_styled_table(doc, sc_hdr, sc_rows, highlight_rows={1, 3}, font_size=7.8)
    add_chart(doc, "chart_14_scenario_ebitda_and_fcf_comparison.png", "Figure 14 — Bear / Base / Bull Scenario Comparison (FY2026E–FY2030E)", "Scenarios & Valuation Summary tabs [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 MD + VALUATION CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "SECTION 4: VALUATION ANALYSIS & PRICE TARGET RECONCILIATION", level=1)

    val_md = VAL_MD_PATH.read_text(encoding="utf-8")
    v_start = val_md.find("## 3. CRITICAL STRUCTURAL ANALYSIS")
    val_body = val_md[v_start:].strip()
    val_chart_hooks = {
        "B. 5-Year Explicit EOY UFCF": ("chart_29_dcf_enterprise_to_equity_bridge.png", "Figure 17 — Consolidated DCF Enterprise-to-Equity Value Bridge ($B)", "DCF tab Base Case (WACC 7.91%, g 2.50%, EOY t=5.0, Market-Value CQP NCI $14.9B)."),
        "C. Live 5×5 DCF Sensitivity": ("chart_28_dcf_sensitivity_heatmap.png", "Figure 16 — Live 5×5 DCF Sensitivity Heatmap ($/share; Center = $329.91 Base DCF)", "DCF tab live SUMPRODUCT sensitivity matrix."),
        "A. 8-Peer US LNG": ("chart_31_peer_comps_ev_ebitda_benchmark.png", "Figure 19 — US LNG & Gas Midstream Peer EV / LTM EBITDA Comparison (2026-11-27)", "Comparable Companies tab; SEC 10-K/10-Q & Yahoo Finance (2026-11-27)."),
        "B. Proportionate Sum-of-the-Parts": ("chart_30_cqp_nci_and_sotp_bridge.png", "Figure 18 — CQP Non-Controlling Interest Rigor & Proportionate SOTP Cross-Check", "Valuation Summary tab; Q3 2026 10-Q & NYSE: CQP ($59.90, 2026-11-27)."),
        "Blended 12-Month Price Target": ("chart_32_valuation_football_field.png", "Figure 20 — Cheniere Energy (NYSE: LNG) Valuation Football Field ($/share)", "Valuation Summary tab; 60% DCF ($329.91) + 40% Comps ($306.64) = $320.60 -> $321.00 PT."),
    }
    emit_markdown_section(doc, val_body, chart_hooks=val_chart_hooks)

    # =========================================================================
    # APPENDIX A: EXTENDED CONSOLIDATED BALANCE SHEET
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: CONSOLIDATED BALANCE SHEET SUMMARY (FY2022A–FY2030E)", level=1)
    bs_hdr = ["Consolidated Balance Sheet ($M)"] + [ws_bs.cell(4, c).value.replace("FY20", "'").replace("Q3 2026A", "Q3'26") for c in is_cols]
    bs_rows = [
        ["Cash & Cash Equivalents (Unrest.)"] + [fmt_num(ws_bs.cell(6, c).value) for c in is_cols],
        ["Restricted Cash"] + [fmt_num(ws_bs.cell(7, c).value) for c in is_cols],
        ["Trade & Other Receivables, Net"] + [fmt_num(ws_bs.cell(8, c).value) for c in is_cols],
        ["Inventory"] + [fmt_num(ws_bs.cell(9, c).value) for c in is_cols],
        ["Total Current Assets"] + [fmt_num(ws_bs.cell(11, c).value) for c in is_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_num(ws_bs.cell(13, c).value) for c in is_cols],
        ["Operating Lease ROU Assets"] + [fmt_num(ws_bs.cell(14, c).value) for c in is_cols],
        ["Non-Curr. Deriv. & Deferred NPNS"] + [fmt_num(ws_bs.cell(15, c).value) for c in is_cols],
        ["Total Assets"] + [fmt_num(ws_bs.cell(18, c).value) for c in is_cols],
        ["Current Debt"] + [fmt_num(ws_bs.cell(21, c).value) for c in is_cols],
        ["Total Current Liabilities"] + [fmt_num(ws_bs.cell(26, c).value) for c in is_cols],
        ["Long-Term Debt"] + [fmt_num(ws_bs.cell(27, c).value) for c in is_cols],
        ["Deferred Tax Liabilities"] + [fmt_num(ws_bs.cell(30, c).value) for c in is_cols],
        ["Total Liabilities"] + [fmt_num(ws_bs.cell(33, c).value) for c in is_cols],
        ["Cheniere Stockholders' Equity"] + [fmt_num(ws_bs.cell(40, c).value) for c in is_cols],
        ["Non-Controlling Interest (Book)"] + [fmt_num(ws_bs.cell(41, c).value) for c in is_cols],
        ["Total Liabilities & Equity"] + [fmt_num(ws_bs.cell(43, c).value) for c in is_cols],
        ["Balance Sheet Check (= 0.00)"] + [f"{float(ws_bs.cell(44, c).value):.2f}" for c in is_cols],
    ]
    add_styled_table(doc, bs_hdr, bs_rows, highlight_rows={4, 8, 13, 14, 16, 17}, font_size=6.7)

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources_list = [
        ("Cheniere Energy, Inc. FY2025 Form 10-K (filed 2026-02-26)", "https://www.sec.gov/Archives/edgar/data/3570/000000357026000005/lng-20251231.htm"),
        ("Cheniere Energy, Inc. Q3 2026 Form 10-Q (filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/3570/000000357026000038/lng-20260930.htm"),
        ("Cheniere Energy, Inc. Q3 2026 Earnings Release Form 8-K Ex-99.1 (filed 2026-10-29)", "https://www.sec.gov/Archives/edgar/data/3570/000000357026000040/cei20263rdqtrerex991.htm"),
        ("Cheniere Energy, Inc. 2026 Definitive Proxy Statement DEF 14A (filed 2026-04-07)", "https://www.sec.gov/Archives/edgar/data/3570/000119312526144572/d93921ddef14a.htm"),
        ("Cheniere Energy, Inc. Form 8-K — Zach Davis Promoted to President & CFO (filed 2026-11-16)", "https://www.sec.gov/Archives/edgar/data/3570/000119312526463597/d158128dex991.htm"),
        ("Cheniere Energy, Inc. Form 8-K — $1.2B 5.800% Senior Notes due 2037 (filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/3570/000119312526444411/d119932dex992.htm"),
        ("SEC EDGAR Company Search — Cheniere Energy, Inc. (CIK 0000003570)", "https://www.sec.gov/edgar/browse/?CIK=0000003570"),
    ]
    for lbl, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.2)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• ")
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, lbl, url)
    add_body_p(doc, "Additional Primary Data Sources: Peer company SEC XBRL filings (CQP, VG, WMB, KMI, TRGP, EPD, OKE, ET through Q2/Q3 2026 Form 10-Q), Yahoo Finance historical closing prices and US 10-Year Treasury Yield (^TNX 4.936%) as of market close 2026-11-27, and Shell LNG Outlook / IEA global LNG demand benchmarks.", font_size=8.5)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status & Internal Review Only:** This report is an internal research draft labeled DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been staged strictly for human analyst verification, supervisory sign-off, and internal workflow evaluation. It may not be published, distributed externally, or relied upon as personalized investment advice or an offer to buy or sell any security.",
        "**Valuation & Assumption Transparency:** All historical financial metrics are sourced directly from Cheniere Energy, Inc. and peer SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A) and verified market feeds as of 2026-11-27. All forward operating projections (FY2026E–FY2030E), cost-of-capital inputs (sector beta, ERP), terminal assumptions, and scenario weights represent explicit analyst estimates [ASSUMPTION] subject to material commodity, operational, regulatory, and macroeconomic variance.",
        "**GAAP vs. Non-GAAP & CQP Non-Controlling Interest Disclosure:** GAAP financial statements are presented as the primary statutory basis. Non-GAAP Consolidated Adjusted EBITDA and Cheniere Distributable Cash Flow are explicitly separated and reconciled per SEC Regulation G. Share-based compensation remains strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Enterprise Value and DCF equity bridges reflect the market value of the 51.4% non-controlling interest in Cheniere Energy Partners, L.P. ($14,903.4M as of 2026-11-27) rather than GAAP carrying book value ($5,415.0M) to eliminate valuation double-counting.",
        "**Standardized Rating Definitions:** BUY (>= +15.0% expected 12-month price appreciation); HOLD (-10.0% to +15.0%); SELL (<= -10.0%).",
    ]
    for d in disclosures:
        add_body_p(doc, d, font_size=8.3, space_after=3.5)

    sign_hdr = ["Role", "Sign-Off Status", "Date"]
    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"],
        ["Compliance & Disclosures Check", "[COMPLIANCE REVIEW — PENDING]", "[DATE]"],
    ]
    add_styled_table(doc, sign_hdr, sign_rows, font_size=8.0, col_widths=[2.4, 3.6, 1.2])

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:,.1f} KB)")


if __name__ == "__main__":
    main()
