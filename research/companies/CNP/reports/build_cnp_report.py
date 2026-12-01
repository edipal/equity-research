#!/usr/bin/env python3
"""Programmatic DOCX Assembly for CenterPoint Energy, Inc. (NYSE: CNP)
Initiating Coverage Report (Task 5).

Reads verified cached values from CNP_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 prose verbatim (converted cleanly to native Word styles with zero raw
markdown tokens), embeds all 22 300-DPI charts at <= 6.0" width, and includes mandatory
Appendices (Extended Model Tables, Hyperlinked Data Sources, Disclosures & Disclaimers).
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/CNP"
MODEL_PATH = COMP_DIR / "models/CNP_Financial_Model_2026-11-30.xlsx"
RES_MD = COMP_DIR / "reports/CNP_Research_Document_2026-11-30.md"
VAL_MD = COMP_DIR / "reports/CNP_Valuation_Analysis_2026-11-30.md"
THESIS_MD = COMP_DIR / "thesis.md"
CHARTS_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/CNP_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xA6, 0x1C, 0x1C)


def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE") -> None:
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
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into Word runs with ZERO raw tokens."""
    # Strip markdown links [text](url) -> text (URLs are hyperlinked in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Parse **bold** and *italic* segments
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        bold = False
        italic = False
        clean = tok
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            bold = True
            clean = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            italic = True
            clean = tok[1:-1]
        # Strip any stray unmatched ** or * markers
        clean = clean.replace("**", "")
        r = p.add_run(clean)
        r.bold = bold
        r.italic = italic
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_h2(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(11.5)
        run.font.bold = True
        run.font.color.rgb = NAVY_RGB


def add_h3(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.size = Pt(10.5)
        run.font.bold = True
        run.font.color.rgb = RGBColor(0x2E, 0x75, 0xB6)


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "•", size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{symbol} ")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    source_note: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = is_hl or (i in bold_rows)
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        return
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(5)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(1)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.color.rgb = GREY_RGB


def render_md_section_to_docx(doc: Document, md_lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables to native Word elements."""
    inline_charts = inline_charts or {}
    i = 0
    n = len(md_lines)
    while i < n:
        ln = md_lines[i].strip()
        if not ln or ln == "---" or ln.startswith("> **DRAFT"):
            i += 1
            continue
        # Markdown table
        if ln.startswith("|") and i + 1 < n and md_lines[i + 1].strip().startswith("|---"):
            headers = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            rows = []
            bold_r = set()
            while i < n and md_lines[i].strip().startswith("|"):
                cells = [c.strip() for c in md_lines[i].strip().strip("|").split("|")]
                if len(cells) < len(headers):
                    cells += [""] * (len(headers) - len(cells))
                if any("**" in c for c in cells[:1]):
                    bold_r.add(len(rows))
                rows.append(cells[:len(headers)])
                i += 1
            add_styled_table(doc, headers, rows, bold_rows=bold_r, font_size=7.8)
            continue
        # Headings
        if ln.startswith("#### "):
            add_h3(doc, ln[5:].strip().replace("`", "").replace("**", ""))
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip().replace("`", "").replace("**", "")
            add_h2(doc, title)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip().replace("`", "").replace("**", "")
            add_h2(doc, title)
            for key, (fn, cap, src) in inline_charts.items():
                if key.lower() in title.lower():
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        # Bullets / numbered items
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip(), symbol="•")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", ln)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}.")
            i += 1
            continue
        # Italic source line
        if ln.startswith("*Source:") and ln.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Normal body paragraph
        add_body(doc, ln)
        i += 1


def extract_md_sections(md_text: str) -> dict[str, list[str]]:
    sections: dict[str, list[str]] = {}
    cur_key = "PREAMBLE"
    sections[cur_key] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur_key = ln[3:].strip()
            sections[cur_key] = []
        else:
            sections[cur_key].append(ln)
    return sections


def fmt_num(v, fmt="int") -> str:
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if fmt == "int":
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    if fmt == "dec1":
        return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"
    if fmt == "price":
        return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"
    if fmt == "pct":
        return f"{v*100:.1f}%"
    if fmt == "pct2":
        return f"{v*100:.2f}%"
    if fmt == "mult":
        return f"{v:.1f}x"
    return str(v)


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

    # Page setup: Letter, 0.70" margins for crisp institutional density
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.left_margin = Inches(0.68)
    sec.right_margin = Inches(0.68)

    # Set default Normal style font to Calibri
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = DARK_RGB

    # Running Header & Footer (all pages after Page 1 via different_first_page_header_footer)
    sec.different_first_page_header_footer = True
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("INITIATING COVERAGE: CenterPoint Energy, Inc. (NYSE: CNP) | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = GREY_RGB

    for ftr_obj in (sec.first_page_footer, sec.footer):
        fp = ftr_obj.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = GREY_RGB
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    set_cell_shading(bc, "FDE8E8")
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.color.rgb = RED_RGB

    # Main Navy Masthead Banner
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    c0.width = Inches(4.7); c1.width = Inches(2.44)
    for c in (c0, c1):
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=75, bottom=75, left=100, right=100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(1)
    r_k = p0.add_run("INITIATING COVERAGE   |   U.S. REGULATED ELECTRIC & MULTI-UTILITIES\n")
    r_k.bold = True; r_k.font.name = "Calibri"; r_k.font.size = Pt(8.5); r_k.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_t = p0.add_run("CenterPoint Energy, Inc. (NYSE: CNP)")
    r_t.bold = True; r_t.font.name = "Calibri"; r_t.font.size = Pt(16.5); r_t.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p0b = c0.add_paragraph()
    p0b.paragraph_format.space_before = Pt(1); p0b.paragraph_format.space_after = Pt(0)
    r_sub = p0b.add_run("Premier Texas Grid-Growth Engine Fairly Valued Amid 4.94% Rates & $4B Equity Plan")
    r_sub.italic = True; r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.font.color.rgb = RGBColor(0xE8, 0xF0, 0xFA)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    for txt, sz, bld, col in [
        ("RATING: HOLD\n", 13.0, True, RGBColor(0xFF, 0xE6, 0x99)),
        ("12M Target Price: $44.00\n", 11.0, True, RGBColor(0xFF, 0xFF, 0xFF)),
        ("Current Price: $40.18 (11/27/26)\n", 8.8, False, RGBColor(0xE8, 0xF0, 0xFA)),
        ("Upside: +9.51% (+11.90% Total)\n", 8.8, True, RGBColor(0xA9, 0xD1, 0x8E)),
        ("Report Date: November 30, 2026", 8.0, False, RGBColor(0xD9, 0xE1, 0xF2)),
    ]:
        rr = p1.add_run(txt)
        rr.bold = bld; rr.font.name = "Calibri"; rr.font.size = Pt(sz); rr.font.color.rgb = col

    # Market Data Strip & Analyst Review Placeholder
    strip_tbl = doc.add_table(rows=2, cols=4)
    strip_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(strip_tbl, color="BFBFBF")
    strip_data = [
        ["52-Week Range: $36.37 – $45.26", "Diluted Mkt Cap: $26.78B ($26,782M)", "Consolidated EV: $51.55B ($51,553M)", "Annual Dividend / Yield: $0.96 / 2.39%"],
        ["SEC CIK: 0001130310 (FYE Dec 31)", "Diluted Shares: 666.55M (Q3 2026)", "Bear / Base / Bull: $32 / $44 / $58", "Analyst: [ANALYST NAME — REVIEW REQUIRED]"],
    ]
    for r_i, row_vals in enumerate(strip_data):
        for c_i, val in enumerate(row_vals):
            cell = strip_tbl.cell(r_i, c_i)
            set_cell_shading(cell, SUBHDR_HEX if r_i == 0 else "F8FAFC")
            set_cell_margins(cell, top=30, bottom=30, left=45, right=45)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            rr = p.add_run(val)
            rr.bold = (r_i == 0 or c_i == 3)
            rr.font.name = "Calibri"; rr.font.size = Pt(7.6); rr.font.color.rgb = DARK_RGB

    # Page 1: 4 Quantified Executive Bullets
    p_hd = doc.add_paragraph()
    p_hd.paragraph_format.space_before = Pt(5); p_hd.paragraph_format.space_after = Pt(2)
    r_hd = p_hd.add_run("INVESTMENT SUMMARY & KEY TAKEAWAYS")
    r_hd.bold = True; r_hd.font.name = "Calibri"; r_hd.font.size = Pt(9.5); r_hd.font.color.rgb = NAVY_RGB

    p1_bullets = [
        "**Initiating at Hold with $44.00 12M Target (+9.51% Price / +11.90% Total Return):** CenterPoint Energy (`NYSE: CNP`) combines one of North America's strongest regulated rate-base growth engines (13.9% Base Case CAGR through 2030E: $31.9B -> $53.6B) with pure-play wires-and-pipes simplicity post-Ohio Gas LDC exit (closed Oct 1, 2026 for $2.62B gross / ~$2.40B net). However, at 19.36x FY2027E EPS ($2.08)—a +1.06x premium to the 10-peer utility median (18.30x)—amid 4.94% 10-year Treasury yields and ~$4.0B of planned equity issuance through 2030E, near-term risk/reward is balanced.",
        "**Houston Electric ERCOT Batch Zero Drives $70.7B 10-Year Capital Plan:** In October 2026, management raised its 10-year capital plan by $4.0B to $70.7B ($38.7B in 2026E–2030E, +$4.5B) to serve ~12 GW of ERCOT Batch Zero large-load requests (~10 GW Base Load + ~2 GW Studied Load) plus 2 GW organic growth—representing a >55% surge over Houston Electric's 21 GW peak demand—backed by $290M Q3 CIAC and $600M customer financial security deposits.",
        "**Top-Decile EPS Visibility & Post-Beryl Credit De-Risking:** Management raised FY2026 Non-GAAP EPS guidance to $1.90–$1.92 (Model: $1.91), initiated FY2027 guidance at $2.07–$2.09 (Model: $2.08), and extended mid-to-high 7%–9% growth through 2030E alongside 6% DPS growth. Following $1.19B Hurricane Beryl non-recourse securitization (Feb 2026), 40% outage-minute reduction under GHRI, and Ohio capital recycling, Moody's revised CNP's outlook to Stable (Baa2/BBB).",
        "**Multi-Methodology Regulated Utility Valuation Blend ($44.37 Unrounded -> $44.00 Target):** Weighting 35% 3-Stage Utility DDM ($37.61 at Ke 8.01%), 25% Normalized Enterprise DCF ($48.47 at WACC 6.21%, g 2.50%, 1.10x steady-state CapEx/D&A; Exit Multiple cross-check $59.79), and 40% Regulated Utility Comps ($47.73 vs. 10 U.S. peers) yields $44.37 (Bear $32 / Base $44 / Bull $58). Accumulate on pullbacks below $38.00.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", size=8.0, space_after=1.6)

    # Page 1: Figure 1 Stock Price Chart (compact width so full Summary Financials table fits on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — CNP 24-Month Share Price vs. XLU Utilities ETF & S&P 500", "Yahoo Finance closing prices through 2026-11-27; Equity Research estimates [ASSUMPTION].", width_in=4.05)

    # Page 1: Compact Financial Summary Table (FY2023A - FY2028E)
    p1_cols = [3, 4, 5, 6, 7, 8, 9]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)"] + [ws_is.cell(3, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenues ($M)"] + [fmt_num(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_num(ws_is.cell(20, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_num(ws_is.cell(22, c).value) for c in p1_cols],
        ["GAAP Net Income ($M)"] + [fmt_num(ws_is.cell(31, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_num(ws_is.cell(36, c).value, "price") for c in p1_cols],
        ["Non-GAAP Adjusted EPS ($/sh)"] + [fmt_num(ws_is.cell(39, c).value, "price") for c in p1_cols],
        ["Dividends Per Share — DPS ($/sh)"] + [fmt_num(ws_is.cell(41, c).value, "price") for c in p1_cols],
        ["Ending Regulated Rate Base ($B)"] + [f"${ws_rev.cell(37, c).value:.1f}B" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_num(ws_cf.cell(20, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, bold_rows={0, 2, 5, 7}, highlight_rows={5}, font_size=7.0,
        source_note="FY2025 10-K, Q3 2026 10-Q, CNP_Financial_Model_2026-11-30.xlsx (FY26E–FY28E [ASSUMPTION]).",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Table of Contents")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"; toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Update fields in Microsoft Word or view the LibreOffice-rendered PDF for dynamically populated page numbers.", size=8.2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCORECARD & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "1. Investment Thesis, Scorecard & Key Catalysts")
    th_secs = extract_md_sections(THESIS_MD.read_text(encoding="utf-8"))
    for k in [
        "1. Core Investment Thesis",
        "2. Key Thesis Pillars & Living Scorecard",
        "3. Disconfirming Evidence & Bear Case Risks (What Could Break the Thesis)",
        "4. Catalyst Calendar (Next 12–18 Months)",
        "5. Entry / Upgrade & Exit / Downgrade Triggers",
    ]:
        if k in th_secs:
            add_h2(doc, k.split(". ", 1)[-1])
            render_md_section_to_docx(doc, th_secs[k])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "2. Company Overview, Operations & Industry Primer (Company 101)")
    res_secs = extract_md_sections(RES_MD.read_text(encoding="utf-8"))
    res_order = [
        ("1. Company Overview", None),
        ("2. Company History & Strategic Transformation", None),
        ("3. Management Team & Corporate Governance", None),
        ("4. Products, Services & Regulatory Rate Architecture",
         ("chart_08_regulatory_roe_and_rate_base_map.png", "Figure 8 — Pro Forma YE 2026E Rate Base ($31.9B), Authorized ROE & Equity Layers", "Q3 2026 Investor Presentation Slide 15 (filed 2026-10-27).")),
        ("5. Customers, Service Territories & Go-to-Market Structure",
         ("chart_09_customer_footprint_by_state.png", "Figure 9 — Metered Customer Footprint by State (YE 2025 / Pro Forma Ex-Ohio)", "FY2025 Form 10-K Item 1 (filed 2026-02-19).")),
        ("6. Industry Overview: U.S. Regulated Electric & Natural Gas Utilities", None),
        ("7. Competitive Landscape & Peer Positioning", None),
        ("8. Market Opportunity & Growth Runway",
         ("chart_07_ercot_batch_zero_load_growth.png", "Figure 7 — Houston Electric ERCOT Batch Zero Large-Load Demand Expansion", "Q3 2026 Investor Presentation Slide 12 (filed 2026-10-27).")),
        ("9. Risk Assessment", None),
    ]
    for sec_key, chart_spec in res_order:
        if sec_key in res_secs:
            add_h2(doc, f"2.{sec_key}")
            render_md_section_to_docx(doc, res_secs[sec_key])
            if chart_spec:
                add_chart(doc, *chart_spec)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "3. Financial Analysis, Projections & Scenario Analysis")

    add_h2(doc, "3.1 Historical Performance & Revenue Architecture (FY2023A – LTM Q3 2026A)")
    add_body(
        doc,
        "Between FY2023A and LTM Q3 2026A, CenterPoint Energy expanded GAAP operating income by +36.4% ($1,760M to $2,401M; +420 bps operating margin expansion from 20.2% to 24.4%) and GAAP EBITDA by +30.3% ($3,161M to $4,118M; 41.9% EBITDA margin) despite divesting its Louisiana/Mississippi gas LDCs in March 2025 ($1,219M proceeds) and navigating Hurricane Beryl restoration costs. Revenue mix has shifted decisively toward higher-margin regulated electric wires: Houston Electric grew from $3,677M in FY2023A to $4,534M in LTM Q3 2026A (+14.9% YoY in 9M 2026), lifting total Electric revenue share from 49.3% in FY2023A to 54.7% in LTM Q3 2026A—a trajectory that accelerates toward 66.1% by FY2031E following the October 1, 2026 divestiture of Ohio Gas LDC (CEOH)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue & Annual Growth Trajectory (FY2023A–FY2031E)", "FY2025 10-K, Q3 2026 10-Q; FY2026E–FY2031E Model Projections [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Revenue by Operating Segment & Utility (FY2023A–FY2031E)", "Revenue Model tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue Disaggregation by U.S. State / Jurisdiction (FY2023A–FY2031E)", "Revenue Model tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_h2(doc, "3.2 Regulated Rate Base, $70.7B Capital Plan & Forward Operating Assumptions [ASSUMPTION]")
    add_body(
        doc,
        "Our Base Case 5-year capital expenditure trajectory matches management's October 2026 expanded plan to the exact dollar: $6.5B in FY2026E, $7.8B in FY2027E, $7.9B in FY2028E, $8.1B in FY2029E, and $8.4B in FY2030E—summing to $38.7B across 2026E–2030E ($28.0B Electric, $10.6B Natural Gas, $0.1B Corporate)—before moderating slightly to $7.6B in FY2031E as CenterPoint transitions into the $32.0B second half (2031E–2035E) of its $70.7B 10-year plan [ASSUMPTION]. Net of depreciation ($1.74B rising to $3.00B) and large-load CIAC offsets, consolidated regulated rate base compounds from $31.9B at YE 2026E (pro forma ex-Ohio) to $53.6B by YE 2030E (13.9% CAGR) and $57.9B by YE 2031E, with Houston Electric rising from 58.0% to 67.0% of total rate base."
    )
    add_body(
        doc,
        "On the Income Statement, we model FY2026E Non-GAAP EPS at $1.91 (exact midpoint of management's raised $1.90–$1.92 guidance; GAAP EPS $2.06 incorporating the estimated Q4 2026E gain on the Ohio Gas LDC divestiture) and FY2027E GAAP/Non-GAAP EPS at $2.08 (exact midpoint of initiated $2.07–$2.09 guidance) despite full-year removal of Ohio Gas revenues (-$620M) and settlement of ~$1.1B in equity forwards by February 2027. Across FY2027E–FY2031E, controlled O&M discipline (management targeting 1%–2% annual reductions), shifting mix toward pure electric T&D wires, and timely TCOS/DCRF/SRP/GRIP/TDSIC tracker recovery expand GAAP EBIT margin from 24.2% (FY2026E) to 30.2% (FY2031E) and GAAP EBITDA margin from 41.8% to 51.1%—with Stock-Based Compensation ($52M–$67M/yr) strictly expensed inside O&M. Diluted EPS compounds from $1.91 (FY2026E) to $2.76 (FY2030E) and $2.94 (FY2031E) alongside 6.0% annual dividend growth ($0.96 -> $1.28)."
    )
    add_chart(doc, "chart_05_rate_base_growth_trajectory.png", "Figure 5 — Consolidated Regulated Rate Base ($B) & Houston Electric Mix", "Revenue Model tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_06_ten_year_capital_plan_breakdown.png", "Figure 6 — Annual Capital Expenditures by Segment ($38.7B 5-Yr / $70.7B 10-Yr Plan)", "Q3 2026 Investor Presentation Slides 5 & 11; Model Projections [ASSUMPTION].")
    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png", "Figure 10 — GAAP EBIT, GAAP EBITDA & Operating Margin Trajectory", "Income Statement tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_11_eps_and_dps_trajectory.png", "Figure 11 — Non-GAAP Diluted EPS, Dividends Per Share & Payout Discipline", "Income Statement tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_h2(doc, "3.3 Cash Flow Profile, Recourse vs. Non-Recourse Securitization Debt & Credit Cushion")
    add_body(
        doc,
        "A defining feature of high-growth regulated utilities is structurally negative Free Cash Flow during peak rate-base investment cycles. CenterPoint's levered FCF (CFO minus CapEx) was -$2,384M in FY2025A and -$2,826M in LTM Q3 2026A, and we project annual FCF deficits of -$3,118M to -$4,062M across FY2026E–FY2030E before narrowing sharply to -$1,846M in FY2031E [ASSUMPTION]. Critically, this deficit does not reflect weak cash generation—CFO nearly doubles from $2,840M in FY2026E to $5,754M in FY2031E—but rather productive, rate-regulated investment earning ~9.7% authorized ROE across 40-year infrastructure assets."
    )
    add_body(
        doc,
        "Balance-sheet rigor requires strictly separating CenterPoint's two debt classes: (1) Corporate and OpCo Recourse Utility Debt ($23,036M at Q3 2026, growing to $38,712M by YE 2031E as debt funds ~55% of incremental rate base), and (2) Non-Recourse, Bankruptcy-Remote VIE Securitization Bonds ($1,867M at Q3 2026, reflecting February 2026's $1,193M Hurricane Beryl Restoration Bond Company III issuance alongside Restoration Bond Company II and SIGECO Securitization, amortizing ~$120M/yr through dedicated non-bypassable customer surcharges with zero recourse to corporate credit). Combining $2.40B net Ohio Gas LDC divestiture proceeds ($1.20B net closing cash in Q4 2026E + $1.20B 6.50% NFGC seller note collected September 30, 2027), ~$4.15B of planned common equity issuance across 2026E–2030E (~$1.1B forwards settling by Feb 2027 + ~$950M/yr ATM 2028E–2030E), and 50% equity credit on $2.7B of hybrid Junior Subordinated Notes keeps rating-agency Adjusted FFO/Debt solidly above Moody's ~12.5% Baa2 downgrade threshold—rebounding cleanly toward 13.4%–13.8% (and ~14%+ on Moody's adjusted basis) by 2030E–2031E."
    )
    add_chart(doc, "chart_12_cfo_capex_and_fcf_bridge.png", "Figure 12 — Operating Cash Flow vs. Peak Grid CapEx & Free Cash Flow Profile", "Cash Flow Statement tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_structure_recourse_vs_vie.png", "Figure 13 — Balance Sheet Debt Architecture: Recourse Utility Debt vs. Non-Recourse VIE Bonds", "Balance Sheet tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_14_ffo_to_debt_credit_cushion.png", "Figure 14 — Credit Cushion: Adjusted FFO / Debt vs. Rating Agency Thresholds", "Cash Flow Statement tab & Q3 2026 Presentation Slides 8, 25–26 [ASSUMPTION].")
    add_chart(doc, "chart_15_debt_maturity_schedule.png", "Figure 15 — Consolidated Long-Term Debt Maturity Schedule (2026–2030)", "FY2025 Form 10-K Note 12 (filed 2026-02-19).")
    add_chart(doc, "chart_16_funding_plan_capital_recycling.png", "Figure 16 — 2026E–2030E Capital Funding Architecture ($38.7B CapEx + Dividends)", "Cash Flow Statement tab & Q3 2026 Presentation Slides 7 & 14 [ASSUMPTION].")

    add_h2(doc, "3.4 Bear / Base / Bull Scenario Analysis [ASSUMPTION]")
    add_body(
        doc,
        "Our workbook employs a single live Case toggle (Scenarios!C5: 1=Bear, 2=Base, 3=Bull) driving all three financial statements, rate base, credit metrics, and valuation tabs simultaneously with verified $0.00 balance-sheet checks across all three cases:"
    )
    sc_tbl_hdrs = ["Scenario Metric", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    sc_tbl_rows = [
        ["Scenario Probability Weight", "25%", "55%", "20%"],
        ["2027E–2031E Capital Plan Multiplier", "0.85x (-15% Deferral)", "1.00x ($38.7B 5Y Plan)", "1.10x (+$10B Upside Start)"],
        ["Houston Electric Growth Adder vs. Base", "-200 bps/yr", "0 bps (Base Plan)", "+150 bps/yr"],
        ["YE 2030E Regulated Rate Base ($B)", "$49.1B (11.4% CAGR)", "$53.6B (13.9% CAGR)", "$56.7B (15.5% CAGR)"],
        ["FY2027E Non-GAAP Diluted EPS ($/sh)", "$1.78", "$2.08", "$2.28"],
        ["FY2030E Non-GAAP Diluted EPS ($/sh)", "$2.36", "$2.76", "$3.09"],
        ["FY2031E Non-GAAP Diluted EPS ($/sh)", "$2.47", "$2.94", "$3.35"],
        ["Dividend Growth Rate (2027E–2031E)", "4.5%/yr", "6.0%/yr", "7.0%/yr"],
        ["DCF Perpetuity g / Steady-State CapEx/D&A", "2.00% / 1.15x", "2.50% / 1.10x", "3.00% / 1.05x"],
        ["Target Forward P/E / Forward EV/EBITDA", "17.5x / 11.4x", "19.5x / 12.4x", "21.0x / 13.4x"],
        ["Full-Case Blended 12M Value ($/sh)", "$32.00 ($31.80 raw)", "$44.00 ($44.37 raw)", "$58.00 ($58.29 raw)"],
        ["Implied Price Return vs. $40.18", "-20.4% (Sell)", "+9.5% (Hold)", "+44.4% (Buy)"],
    ]
    add_styled_table(doc, sc_tbl_hdrs, sc_tbl_rows, bold_rows={3, 4, 6, 10, 11}, highlight_rows={10}, font_size=8.0,
                     source_note="CNP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) across Cases 1, 2, and 3 [ASSUMPTION].")
    add_chart(doc, "chart_17_scenario_comparison_eps_and_rb.png", "Figure 17 — Bear / Base / Bull Scenario Analysis: EPS Compounding & Implied Equity Value", "Scenarios & Valuation Summary tabs, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 VALUATION DOC + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "4. Valuation Analysis & 12-Month Price Target ($44.00 — Hold)")
    val_secs = extract_md_sections(VAL_MD.read_text(encoding="utf-8"))
    val_order = [
        ("1. Executive Valuation Summary", None),
        ("3. WACC & Cost of Equity Build (Gross-Capitalization `E + D + P`)", None),
        ("4. Methodology 1: 3-Stage Regulated Utility DDM (35% Weight)",
         [("chart_29_ddm_sensitivity_heatmap.png", "Figure 29 — Regulated Utility 3-Stage DDM Sensitivity Heatmap (Ke × g_DDM)", "DCF tab (B80:G85), CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")]),
        ("5. Methodology 2: Normalized Enterprise DCF (25% Weight)",
         [("chart_30_dcf_valuation_bridge_waterfall.png", "Figure 30 — Normalized Enterprise DCF Bridge: EV to Equity Value ($48.47/sh)", "DCF tab Equity Bridge, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."),
          ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — Normalized Enterprise DCF Sensitivity Heatmap (WACC × Terminal g)", "DCF tab (B71:G76), CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")]),
        ("6. Methodology 3: Regulated Utility Trading Comps (40% Weight)",
         [("chart_31_peer_valuation_multiples.png", "Figure 31 — Regulated Utility Comparable Companies: Forward P/E & LTM EV/EBITDA", "Yahoo Finance (2026-11-27/30); Comparable Companies tab.")]),
        ("7. Valuation Summary, Football Field & Scenario Cross-Check",
         [("chart_32_valuation_football_field.png", "Figure 32 — CenterPoint Energy (NYSE: CNP) Valuation Football Field", "Valuation Summary tab, CNP_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")]),
        ("8. Key Catalysts & Valuation Risks", None),
    ]
    for sec_key, charts in val_order:
        if sec_key in val_secs:
            clean_title = sec_key.replace("`", "")
            add_h2(doc, f"4.{clean_title}")
            render_md_section_to_docx(doc, val_secs[sec_key])
            if charts:
                for cs in charts:
                    add_chart(doc, *cs)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL STATEMENTS (FY2023A - FY2031E FROM EXCEL)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix A: Extended Financial Statements (FY2023A – FY2031E)")

    ext_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    ext_hdrs_is = ["Income Statement ($M, ex-EPS)"] + [ws_is.cell(3, c).value for c in ext_cols]
    is_spec = [
        (10, "Total Revenues", "int", True, True),
        (13, "  Utility Fuel, Nat Gas & Purchased Power", "int", False, False),
        (15, "  Operation & Maintenance (incl. SBC)", "int", False, False),
        (16, "  Depreciation & Amortization", "int", False, False),
        (17, "  Property, Franchise & Other Operating Taxes", "int", False, False),
        (20, "Operating Income (GAAP EBIT)", "int", True, False),
        (22, "GAAP EBITDA (SBC Expensed)", "int", True, False),
        (24, "  Interest Expense — Recourse Utility Debt", "int", False, False),
        (25, "  Interest Expense — Non-Recourse VIE Bonds", "int", False, False),
        (26, "  Divestiture Gain/(Loss) & ZENS MTM, Net", "int", False, False),
        (27, "  Other Income, Net (AFUDC & Seller Note)", "int", False, False),
        (29, "Income Before Income Taxes (EBT)", "int", True, False),
        (30, "Income Tax Expense", "int", False, False),
        (31, "GAAP Net Income", "int", True, True),
        (35, "Weighted Average Diluted Shares (M)", "dec1", False, False),
        (36, "GAAP Diluted EPS ($/sh)", "price", True, False),
        (39, "Non-GAAP Adjusted Diluted EPS ($/sh)", "price", True, True),
        (41, "Common Dividends Per Share ($/sh)", "price", True, False),
    ]
    rows_is, b_is, hl_is = [], set(), set()
    for idx_r, (r_num, lbl, fmt, is_b, is_hl) in enumerate(is_spec):
        rows_is.append([lbl] + [fmt_num(ws_is.cell(r_num, c).value, fmt) for c in ext_cols])
        if is_b: b_is.add(idx_r)
        if is_hl: hl_is.add(idx_r)
    add_h2(doc, "A.1 Consolidated Income Statement (US GAAP & Non-GAAP Memo)")
    add_styled_table(doc, ext_hdrs_is, rows_is, bold_rows=b_is, highlight_rows=hl_is, font_size=6.8,
                     source_note="FY2025 10-K, Q3 2026 10-Q, CNP_Financial_Model_2026-11-30.xlsx (Income Statement tab; FY26E–FY31E [ASSUMPTION]).")

    ext_hdrs_bs = ["Balance Sheet ($M)"] + [ws_bs.cell(3, c).value for c in ext_cols]
    bs_spec = [
        (5,  "  Cash & Cash Equivalents (incl. VIE)", "int", False, False),
        (7,  "  Accounts Receivable & Unbilled Rev, Net", "int", False, False),
        (9,  "  Current Assets Held for Sale (LA/MS; OH)", "int", False, False),
        (10, "  NFGC 6.50% Seller Note Receivable", "int", False, False),
        (12, "Total Current Assets", "int", True, False),
        (16, "Property, Plant & Equipment, Net", "int", True, False),
        (17, "  Goodwill", "int", False, False),
        (18, "  Regulatory Assets (Non-Current, incl. VIE)", "int", False, False),
        (21, "TOTAL ASSETS", "int", True, True),
        (30, "Total Current Liabilities", "int", True, False),
        (32, "Total Recourse Utility & Corporate Debt", "int", True, False),
        (33, "Total Non-Recourse VIE Securitization Bonds", "int", True, False),
        (35, "  Deferred Income Taxes, Net", "int", False, False),
        (38, "TOTAL LIABILITIES", "int", True, False),
        (42, "TOTAL SHAREHOLDERS' EQUITY", "int", True, False),
        (43, "TOTAL LIABILITIES & EQUITY", "int", True, True),
        (45, "Balance Sheet Check (Must = 0.00)", "dec1", True, False),
    ]
    rows_bs, b_bs, hl_bs = [], set(), set()
    for idx_r, (r_num, lbl, fmt, is_b, is_hl) in enumerate(bs_spec):
        rows_bs.append([lbl] + [fmt_num(ws_bs.cell(r_num, c).value, fmt) for c in ext_cols])
        if is_b: b_bs.add(idx_r)
        if is_hl: hl_bs.add(idx_r)
    add_h2(doc, "A.2 Consolidated Balance Sheet (Recourse vs. Non-Recourse Debt Separated)")
    add_styled_table(doc, ext_hdrs_bs, rows_bs, bold_rows=b_bs, highlight_rows=hl_bs, font_size=6.8,
                     source_note="FY2025 10-K, Q3 2026 10-Q, CNP_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; FY26E–FY31E [ASSUMPTION]).")

    ext_hdrs_cf = ["Cash Flow Statement ($M)"] + [ws_cf.cell(3, c).value for c in ext_cols]
    cf_spec = [
        (5,  "  GAAP Net Income", "int", False, False),
        (6,  "  Depreciation & Amortization", "int", False, False),
        (7,  "  Stock-Based Compensation", "int", False, False),
        (10, "  Deferred Income Taxes", "int", False, False),
        (19, "Net Cash Provided by Operating Activities (CFO)", "int", True, True),
        (25, "  Capital Expenditures", "int", True, False),
        (27, "  Proceeds from Divestitures & Seller Note", "int", False, False),
        (29, "Net Cash Used in Investing Activities (CFI)", "int", True, False),
        (20, "Memo: Levered Free Cash Flow (CFO - CapEx)", "int", True, False),
        (33, "  Net Recourse Utility Debt Issuance", "int", False, False),
        (34, "  Net Non-Recourse VIE Securitization Debt", "int", False, False),
        (35, "  Net Common Stock Issuance (ATM/Forwards)", "int", False, False),
        (36, "  Common Stock Dividends Paid", "int", False, False),
        (38, "Net Cash Provided by Financing Activities (CFF)", "int", True, False),
        (41, "Ending Cash & Cash Equivalents", "int", True, True),
        (50, "Adjusted FFO / Rating Agency Debt (%)", "pct", True, False),
    ]
    rows_cf, b_cf, hl_cf = [], set(), set()
    for idx_r, (r_num, lbl, fmt, is_b, is_hl) in enumerate(cf_spec):
        rows_cf.append([lbl] + [fmt_num(ws_cf.cell(r_num, c).value, fmt) for c in ext_cols])
        if is_b: b_cf.add(idx_r)
        if is_hl: hl_cf.add(idx_r)
    add_h2(doc, "A.3 Consolidated Cash Flow Statement & Credit Profile")
    add_styled_table(doc, ext_hdrs_cf, rows_cf, bold_rows=b_cf, highlight_rows=hl_cf, font_size=6.8,
                     source_note="FY2025 10-K, Q3 2026 10-Q, CNP_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab; FY26E–FY31E [ASSUMPTION]).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_h1(doc, "Appendix B: Data Sources & References")
    add_body(doc, "All historical financial statements, regulatory parameters, segment disclosures, executive biographies, and balance sheet debt structures are verified against primary SEC EDGAR filings (CIK 0001130310) and live market feeds as of November 27–30, 2026:")

    sources = [
        ("CenterPoint Energy, Inc. FY2025 Form 10-K (filed February 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000113031026000008/cnp-20251231.htm"),
        ("CenterPoint Energy, Inc. Q3 2026 Form 10-Q (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000113031026000048/cnp-20260930.htm"),
        ("CenterPoint Energy, Inc. Q3 2026 Earnings Release (Ex-99.1) & Investor Presentation (Ex-99.2), Form 8-K (filed October 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000110465926118963/tm2628051d1_8k.htm"),
        ("CenterPoint Energy, Inc. 2026 Definitive Proxy Statement, DEF 14A (filed March 4, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000110465926023457/tm261341-3_def14a.htm"),
        ("CenterPoint Energy, Inc. Q2 2026 Form 10-Q (filed July 28, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000113031026000041/cnp-20260630.htm"),
        ("CenterPoint Energy, Inc. Q1 2026 Form 10-Q (filed April 23, 2026)", "https://www.sec.gov/Archives/edgar/data/1130310/000113031026000028/cnp-20260331.htm"),
        ("SEC EDGAR XBRL CompanyFacts API — CIK 0001130310 (accessed November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001130310.json"),
        ("CenterPoint Energy Investor Relations Portal", "https://investors.centerpointenergy.com/"),
        ("Yahoo Finance Market Data (CNP, 10 U.S. Utility Peers, XLU, ^GSPC, ^TNX 10Y Treasury; Market Close November 27, 2026)", "https://finance.yahoo.com/quote/CNP/"),
    ]
    for idx_s, (label, url) in enumerate(sources, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.5)
        r_idx = p.add_run(f"{idx_s}. ")
        r_idx.bold = True; r_idx.font.name = "Calibri"; r_idx.font.size = Pt(9.0); r_idx.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Status & Internal Review Requirement:** This document is staged strictly as a DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. It has not undergone final supervisory analyst approval and must not be distributed externally, published, or relied upon for trading or portfolio execution without formal human analyst verification and sign-off.",
        "**Not Investment Advice / No Solicitation:** This research draft is prepared solely for institutional analytical evaluation and informational discussion. Nothing herein constitutes personalized investment advice, a recommendation or solicitation to buy, sell, or hold any security, or legal, tax, or accounting advice.",
        "**Forward-Looking Assumptions & Methodology Disclosures:** All financial projections (FY2026E–FY2031E), rate base roll-forwards, WACC/CAPM inputs, DDM Stage 2–3 glidepaths, Normalized Enterprise DCF terminal CapEx/D&A ratios, and trading multiple targets are analyst estimates labeled [ASSUMPTION]. Regulated utility DCF Terminal Value exceeds 70% of Enterprise Value (120.6%) due to structurally negative near-term FCF during peak grid expansion; this diagnostic concentration is disclosed transparently rather than obscured by tuning WACC or terminal growth.",
        "**GAAP vs. Non-GAAP Separation:** Primary financial statements and EBITDA/EBIT metrics follow US GAAP with Stock-Based Compensation strictly expensed. Management Non-GAAP EPS guidance (excluding ZENS mark-to-market, divestiture gains/losses, and non-rate-base TEEEF impacts) is explicitly separated and reconciled.",
        "**Standardized Rating Definitions:** Buy = expected 12-month price return >= +15.0%; Hold = expected 12-month price return between -10.0% and +15.0%; Sell = expected 12-month price return <= -10.0%.",
    ]
    for d_txt in disclaimers:
        add_bullet(doc, d_txt, symbol="▪", size=8.6, space_after=3.5)

    # Mandatory Review Sign-Off Box
    so_tbl = doc.add_table(rows=2, cols=3)
    so_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(so_tbl, color=NAVY_HEX)
    so_hdrs = ["Primary Analyst Review", "Supervisory Analyst Approval", "Draft Stage Date"]
    so_vals = ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 (Market Close: 2026-11-27)"]
    for j in range(3):
        c_h = so_tbl.cell(0, j); set_cell_shading(c_h, NAVY_HEX); set_cell_margins(c_h, top=40, bottom=40, left=60, right=60)
        ph = c_h.paragraphs[0]; ph.paragraph_format.space_after = Pt(0)
        rh = ph.add_run(so_hdrs[j]); rh.bold = True; rh.font.name = "Calibri"; rh.font.size = Pt(8.5); rh.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        c_v = so_tbl.cell(1, j); set_cell_shading(c_v, SUBHDR_HEX); set_cell_margins(c_v, top=55, bottom=55, left=60, right=60)
        pv = c_v.paragraphs[0]; pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(so_vals[j]); rv.bold = True; rv.font.name = "Calibri"; rv.font.size = Pt(8.5); rv.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
