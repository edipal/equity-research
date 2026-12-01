#!/usr/bin/env python3
"""
Task 5: Institutional DOCX Initiation Report Assembler for Lowe's Companies, Inc. (NYSE: LOW)
Pulls live recalculated numbers from LOW_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates Task 1 Company Research prose cleanly (zero raw markdown tokens),
embeds all 22 300-DPI PNG charts sequentially (<= 6.0" wide), and adds clickable SEC EDGAR
hyperlinks + mandatory Disclosures & Important Disclaimers appendix.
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
LOW_DIR = REPO_ROOT / "research" / "companies" / "LOW"
MODEL_PATH = LOW_DIR / "models" / "LOW_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = LOW_DIR / "reports" / "LOW_Research_Document_2026-11-30.md"
VALUATION_MD = LOW_DIR / "reports" / "LOW_Valuation_Analysis_2026-11-30.md"
CHART_DIR = LOW_DIR / "reports" / "charts"
OUT_DOCX = LOW_DIR / "reports" / "LOW_Initiation_Report_2026-11-30.docx"

# Institutional Color Constants
HEX_NAVY = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_ZEBRA = "F2F5F9"
HEX_TOTAL = "BDD7EE"
HEX_BORDER = "BFBFBF"
HEX_ALERT = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x55, 0x55, 0x55)
RGB_RED = RGBColor(0x9C, 0x00, 0x06)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
rev_ws = wb["Revenue Model"]
is_ws = wb["Income Statement"]
cf_ws = wb["Cash Flow Statement"]
bs_ws = wb["Balance Sheet"]
scen_ws = wb["Scenarios"]
wacc_ws = wb["WACC"]
dcf_ws = wb["DCF"]
cmp_ws = wb["Comparable Companies"]
vs_ws = wb["Valuation Summary"]


# =============================================================================
# XML / DOCX HELPERS
# =============================================================================
def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4", val="single") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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


def add_hyperlink(paragraph, url: str, text: str, color_hex="0563C1") -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_page_number_field(run) -> None:
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


def add_styled_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK, force_bold: bool = False) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly into native Word runs with ZERO raw markdown tokens."""
    # Strip markdown links [label](url) -> label (preserve clean prose; appendix holds full hyperlinks)
    clean = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove stray backticks
    clean = clean.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*[^*]+\*\*)", clean)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            inner = part[2:-2].replace("*", "")
            r = p.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Split remaining *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                    r.bold = force_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp.replace("*", ""))
                    r.bold = force_bold
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_section_banner(doc, title: str, keep_with_next: bool = True) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(tbl)
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.1)
    set_cell_shading(cell, HEX_NAVY)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = keep_with_next
    r = p.add_run(title.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_WHITE
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_subhead(doc, title: str, size: float = 10.8) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size, base_color=RGB_DARK)


def add_bullet(doc, text: str, symbol: str = "■ ", size: float = 9.2, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.bold = True
    r0.font.color.rgb = RGB_NAVY
    add_styled_runs(p, text, base_size=size, base_color=RGB_DARK)


fig_counter = 0


def add_chart(doc, filename: str, title: str, source: str, width_in: float = 5.9) -> None:
    global fig_counter
    fig_counter += 1
    img_path = CHART_DIR / filename
    assert img_path.exists(), f"Missing chart: {img_path}"

    pt = doc.add_paragraph()
    pt.paragraph_format.space_before = Pt(6)
    pt.paragraph_format.space_after = Pt(2)
    pt.paragraph_format.keep_with_next = True
    rt = pt.add_run(f"Figure {fig_counter} - {title}")
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.font.bold = True
    rt.font.color.rgb = RGB_NAVY

    pi = doc.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.paragraph_format.space_before = Pt(1)
    pi.paragraph_format.space_after = Pt(2)
    pi.paragraph_format.keep_with_next = True
    pi.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(0)
    ps.paragraph_format.space_after = Pt(6)
    rs = ps.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8.0)
    rs.font.italic = True
    rs.font.color.rgb = RGB_GREY


def add_data_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                   right_align_from: int = 1, bold_rows: set[int] | None = None,
                   total_rows: set[int] | None = None, font_size: float = 8.2,
                   title: str | None = None, source: str | None = None) -> None:
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = "Calibri"
        rt.font.size = Pt(9.5)
        rt.font.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = HEX_TOTAL if is_tot else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_val = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = RGB_GREY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown file into sections keyed by '## <heading>'."""
    lines = md_path.read_text().splitlines()
    secs: dict[str, list[str]] = {}
    curr = "_HEADER"
    secs[curr] = []
    for ln in lines:
        if ln.startswith("## "):
            curr = ln[3:].strip()
            secs[curr] = []
        else:
            secs[curr].append(ln)
    return secs


def render_md_block(doc, lines: list[str], skip_tables: bool = False) -> None:
    """Render markdown prose, ###/#### subheadings, bullets, and pipe tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_subhead(doc, ln[5:].strip(), size=10.0)
            i += 1
            continue
        if ln.startswith("### "):
            add_subhead(doc, ln[4:].strip(), size=10.6)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            # Collect pipe table
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if not skip_tables and len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                b_rows = set()
                for idx, tl in enumerate(tbl_lines[2:]):
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any("**" in c for c in cells):
                            b_rows.add(len(body_rows))
                        body_rows.append(cells)
                if body_rows:
                    add_data_table(doc, hdrs, body_rows, right_align_from=len(hdrs), bold_rows=b_rows, font_size=8.0)
            continue
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet(doc, ln[2:].strip(), symbol="• ", size=9.3)
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)", ln)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), symbol=f"{m_num.group(1)}. ", size=9.3)
            i += 1
            continue
        if ln.startswith("*Source:"):
            ps = doc.add_paragraph()
            ps.paragraph_format.space_before = Pt(0)
            ps.paragraph_format.space_after = Pt(5)
            add_styled_runs(ps, ln, base_size=8.0, base_color=RGB_GREY)
            i += 1
            continue
        add_body(doc, ln, size=9.5)
        i += 1


# =============================================================================
# BUILD DOCUMENT
# =============================================================================
def build_report() -> None:
    global fig_counter
    fig_counter = 0

    doc = Document()
    for s in doc.sections:
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)
        s.top_margin = Inches(0.55)
        s.bottom_margin = Inches(0.55)
        s.left_margin = Inches(0.68)
        s.right_margin = Inches(0.68)
        s.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hdr = s.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Lowe's Companies, Inc. (NYSE: LOW) — Initiating Coverage | Nov 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = RGB_GREY

        # Running Footer (Pages 2+)
        ftr = s.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = RGB_GREY
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"
        fr_pg.font.size = Pt(7.8)
        fr_pg.font.color.rgb = RGB_GREY
        add_page_number_field(fr_pg)

        # Page 1 Footer
        fftr = s.first_page_footer
        ffp = fftr.paragraphs[0]
        ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   [ANALYST NAME — REVIEW REQUIRED]   |   Page 1")
        ffr.font.name = "Calibri"
        ffr.font.size = Pt(7.8)
        ffr.font.bold = True
        ffr.font.color.rgb = RGB_RED

    # Pull live headline values from recalculated workbook
    rating = str(vs_ws["B5"].value)
    curr_px = float(vs_ws["B6"].value)
    pt_px = float(vs_ws["B7"].value)
    pt_raw = float(vs_ws["G17"].value)
    imp_ret = float(vs_ws["B8"].value)
    mcap_b = float(dcf_ws["C12"].value) / 1000.0
    ev_b = float(dcf_ws["C18"].value) / 1000.0
    gdebt_b = float(dcf_ws["C13"].value) / 1000.0
    cash_b = float(dcf_ws["C16"].value) / 1000.0
    ndebt_b = gdebt_b - cash_b
    wacc_v = float(wacc_ws["B29"].value)
    g_v = float(dcf_ws["C21"].value)
    dcf_perp = float(dcf_ws["C55"].value)
    dcf_exit = float(dcf_ws["D55"].value)
    bear_bl = float(vs_ws["F23"].value)
    bull_bl = float(vs_ws["F25"].value)
    pw_val = float(vs_ws["G26"].value)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Strip
    dtbl = doc.add_table(rows=1, cols=1)
    dtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(dtbl)
    dc = dtbl.cell(0, 0)
    dc.width = Inches(7.14)
    set_cell_shading(dc, HEX_ALERT)
    set_cell_margins(dc, top=30, bottom=30, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0)
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.5)
    dr.font.bold = True
    dr.font.color.rgb = RGB_RED

    # Main Navy Masthead
    mtbl = doc.add_table(rows=1, cols=2)
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(mtbl)
    c_left, c_right = mtbl.cell(0, 0), mtbl.cell(0, 1)
    c_left.width = Inches(5.04)
    c_right.width = Inches(2.10)
    for c in (c_left, c_right):
        set_cell_shading(c, HEX_NAVY)
        set_cell_margins(c, top=48, bottom=48, left=90, right=90)
    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after = Pt(0)
    r1 = pl.add_run("INITIATING COVERAGE\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.8); r1.font.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Lowe's Companies, Inc. (NYSE: LOW)")
    r2.font.name = "Calibri"; r2.font.size = Pt(15.0); r2.font.bold = True; r2.font.color.rgb = RGB_WHITE

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0)
    pr.paragraph_format.space_after = Pt(0)
    r3 = pr.add_run("November 30, 2026\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.font.bold = True; r3.font.color.rgb = RGB_WHITE
    r4 = pr.add_run("Home Improvement Retail\nMarket Close: Nov 27, 2026")
    r4.font.name = "Calibri"; r4.font.size = Pt(7.8); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(0); sp0.paragraph_format.space_after = Pt(2)

    # Top Split Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
    split_tbl = doc.add_table(rows=1, cols=2)
    split_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(split_tbl)
    sc_l, sc_r = split_tbl.cell(0, 0), split_tbl.cell(0, 1)
    sc_l.width = Inches(2.58)
    sc_r.width = Inches(4.56)
    set_cell_margins(sc_l, top=10, bottom=10, left=0, right=45)
    set_cell_margins(sc_r, top=6, bottom=6, left=30, right=0)

    # Nested Rating Box in sc_l
    rtbl = sc_l.add_table(rows=11, cols=2)
    set_table_borders(rtbl, color=HEX_BORDER, sz="4")
    rating_items = [
        ("Rating", rating, True),
        ("Price (Nov 27, 2026)", f"${curr_px:.2f}", True),
        ("12M Price Target", f"${pt_px:.2f} ({imp_ret:+.1%})", True),
        ("52-Week Range", "$177.33 - $288.04", False),
        ("Market Cap (Diluted)", f"${mcap_b:.1f}B", False),
        ("Enterprise Value", f"${ev_b:.1f}B", False),
        ("Net Financial Debt", f"${ndebt_b:.1f}B", False),
        ("Div. Yield (Fwd)", "~2.1% ($5.00 Run-Rate)", False),
        ("Bear / Bull Range", f"${bear_bl:.0f} / ${bull_bl:.0f}", False),
        ("Prepared For Review", "[ANALYST NAME — REVIEW REQ.]", False),
        ("Review Status", "DRAFT — INTERNAL ONLY", False),
    ]
    for idx, (k, v, hi) in enumerate(rating_items):
        c0, c1 = rtbl.cell(idx, 0), rtbl.cell(idx, 1)
        c0.width = Inches(1.18); c1.width = Inches(1.34)
        bg = HEX_TOTAL if idx in (0, 2) else (HEX_ZEBRA if idx % 2 == 1 else "FFFFFF")
        set_cell_shading(c0, bg); set_cell_shading(c1, bg)
        set_cell_margins(c0, top=14, bottom=14, left=35, right=20)
        set_cell_margins(c1, top=14, bottom=14, left=20, right=35)
        p0, p1 = c0.paragraphs[0], c1.paragraphs[0]
        p0.paragraph_format.space_after = Pt(0); p1.paragraph_format.space_after = Pt(0)
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rk = p0.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.5); rk.font.bold = hi; rk.font.color.rgb = RGB_DARK
        rv = p1.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.5); rv.font.bold = hi
        rv.font.color.rgb = RGB_NAVY if hi else (RGB_RED if idx == 10 else RGB_DARK)
    # Remove default empty first paragraph in sc_l
    sc_l.paragraphs[0]._element.getparent().remove(sc_l.paragraphs[0]._element)

    # Right cell: Figure 1 (sized cleanly to 4.15" so zero right-edge clipping!)
    fig_counter = 1
    pr_t = sc_r.paragraphs[0]
    pr_t.paragraph_format.space_before = Pt(0); pr_t.paragraph_format.space_after = Pt(1)
    rft = pr_t.add_run("Figure 1 - Lowe's 2-Year Share Price & Relative Performance vs. HD & S&P 500")
    rft.font.name = "Calibri"; rft.font.size = Pt(7.8); rft.font.bold = True; rft.font.color.rgb = RGB_NAVY
    pr_img = sc_r.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0); pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.15))
    pr_s = sc_r.add_paragraph()
    pr_s.paragraph_format.space_before = Pt(0); pr_s.paragraph_format.space_after = Pt(0)
    rfs = pr_s.add_run("Source: Yahoo Finance daily closes through 2026-11-27; internal draft target.")
    rfs.font.name = "Calibri"; rfs.font.size = Pt(6.8); rfs.font.italic = True; rfs.font.color.rgb = RGB_GREY

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(1); sp1.paragraph_format.space_after = Pt(1)

    # Page 1 Thesis Headline Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    bc = bar_tbl.cell(0, 0); bc.width = Inches(7.14)
    set_cell_shading(bc, HEX_SUBHDR)
    set_cell_margins(bc, top=28, bottom=28, left=75, right=75)
    bp = bc.paragraphs[0]; bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD ($255 PT) | COMPLEX PRO PIVOT MEETS RATE LOCK-IN; AWAITING BUYBACK RESUMPTION")
    br.font.name = "Calibri"; br.font.size = Pt(8.8); br.font.bold = True; br.font.color.rgb = RGB_NAVY

    # 4 Quantified Page 1 Thesis Bullets (crisp & dense to fit full Page 1 cleanly)
    p1_bullets = [
        "**Initiating at HOLD with a $255.00 12-Month Price Target (+7.8% upside; ~+10.0% total return incl. ~2.1% dividend yield).** Lowe's operates an elite U.S. home-improvement duopoly (1,762 stores, $92.4B LTM sales, 14.1% GAAP EBITDA margin) trading at 12.8x LTM EV/EBITDA vs. 17.0x for Home Depot and 14.7x peer median. With 10Y UST at 4.94% driving our 7.96% WACC, our 60% DCF ($243.96 Perp / $258.57 Exit) and 40% Comps ($263.56 EV/EBITDA / $264.27 P/E) blend yields $254.87 ($255 PT), squarely inside HOLD territory (-10% to +15%).",
        "**Transformational $10.1B Complex Pro pivot (FBM + ADG) adds ~$250B TAM, but brings near-term margin dilution.** Acquiring Artisan Design Group ($1.3B, June 2025) and Foundation Building Materials ($8.8B, Oct 2025) adds >540 branches and ~$7.7B in FY26E wholesale Pro revenue (~35.5% consolidated Pro mix [ASSUMPTION]). Core Retail expanded 9M FY26 EBIT margin +18 bps YoY to 13.17%, while consolidated FY26E GAAP EBIT margin dips to 11.1% (11.5% Adj.) due to wholesale mix and $397M (~43 bps) of acquisition intangible amortization.",
        "**Retail resilience and +17.4% online surge offset big-ticket DIY pressure, temporarily aided by $331M IEEPA tariff refunds.** Q3 FY26 marked Lowe's sixth consecutive positive comp quarter (+1.8%; 9M26 +0.8%) as online added +215 bps to Q3 comps. However, 9M26 transactions fell -1.1% YoY amid mortgage lock-in, and lapping $331M of non-recurring 9M26 Supreme Court IEEPA tariff refunds creates an optical FY27E gross-margin headwind.",
        "**Deleveraging toward 2.75x pauses buybacks until H2 FY27E; December 2026 Investor Day is the key catalyst.** Post-FBM gross financial debt sits at $37.5B ($33.8B net, excl. $4.5B ASC 842 leases; 3.07x Lease-Adj. Debt/EBITDAR), pausing buybacks ($14.1B FY22 -> $0.45B FY26E [ASSUMPTION]). Durable $7.3B-$9.8B annual FCF funds Lowe's 60+ yr Dividend King payout and debt paydown, unlocking $2.5B-$5.5B/yr buybacks from H2 FY27E."
    ]
    for btxt in p1_bullets:
        add_bullet(doc, btxt, symbol="■ ", size=7.8, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (compact 10-row institutional tearsheet table)
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    def fmt_row(ws, r, fn):
        return [fn(ws.cell(r, c).value) for c in p1_cols]

    ev_curr = float(dcf_ws["C18"].value)
    p1_rows = [
        ["Net Sales ($M)"] + fmt_row(is_ws, 6, lambda v: f"${v:,.0f}"),
        ["  YoY Revenue Growth (%)"] + ["N/A"] + [f"{(is_ws.cell(6, c).value/is_ws.cell(6, p).value - 1)*100:+.1f}%" for p, c in [(3,4),(4,5),(5,7),(7,8)]],
        ["GAAP Gross Margin (%)"] + fmt_row(is_ws, 10, lambda v: f"{v*100:.1f}%"),
        ["GAAP Operating Margin (EBIT %)"] + fmt_row(is_ws, 15, lambda v: f"{v*100:.1f}%"),
        ["GAAP EBITDA ($M) / Margin (%)"] + [f"${is_ws.cell(27, c).value:,.0f} ({is_ws.cell(28, c).value*100:.1f}%)" for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + fmt_row(is_ws, 24, lambda v: f"${v:.2f}"),
        ["Adjusted Diluted EPS ($)"] + fmt_row(is_ws, 33, lambda v: f"${v:.2f}"),
        ["Levered Free Cash Flow ($M)"] + fmt_row(cf_ws, 29, lambda v: f"${v:,.0f}"),
        ["P/E (GAAP Diluted, x)"] + [f"{curr_px/is_ws.cell(24, c).value:.1f}x" for c in p1_cols],
        ["EV / Revenue (x)  |  EV / EBITDA (x)"] + [f"{ev_curr/is_ws.cell(6, c).value:.2f}x  |  {ev_curr/is_ws.cell(27, c).value:.1f}x" for c in p1_cols],
    ]
    # Build ultra-clean compact Page 1 table with tighter row padding so entire tearsheet lands cleanly on Page 1!
    p1_tbl = doc.add_table(rows=1 + len(p1_rows), cols=6)
    p1_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(p1_tbl)
    p1_hdrs = ["Financial & Valuation Summary", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_w = [2.24, 0.98, 0.98, 0.98, 0.98, 0.98]
    for j, h in enumerate(p1_hdrs):
        cell = p1_tbl.rows[0].cells[j]
        cell.width = Inches(p1_w[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=22, bottom=22, left=45, right=45)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(7.3); r.font.bold = True; r.font.color.rgb = RGB_WHITE
    for i, rdata in enumerate(p1_rows):
        is_tot = (i == 9)
        is_bld = i in (0, 4, 5, 7, 9)
        bg = HEX_TOTAL if is_tot else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = p1_tbl.rows[i + 1].cells[j]
            cell.width = Inches(p1_w[j])
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=16, bottom=16, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val); r.font.name = "Calibri"; r.font.size = Pt(7.2); r.font.bold = is_bld; r.font.color.rgb = RGB_DARK
    ps_p1 = doc.add_paragraph()
    ps_p1.paragraph_format.space_before = Pt(2); ps_p1.paragraph_format.space_after = Pt(0)
    rs_p1 = ps_p1.add_run("Source: Lowe's FY25 10-K, Q3 FY26 10-Q, internal Base Case draft [ASSUMPTION]. 'A' = GAAP Actual; 'E' = Estimate. Multiples at $236.46 / $166.8B EV (excl. ASC 842 leases).")
    rs_p1.font.name = "Calibri"; rs_p1.font.size = Pt(6.8); rs_p1.font.italic = True; rs_p1.font.color.rgb = RGB_GREY

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & INVESTMENT THESIS OVERVIEW
    # =========================================================================
    add_section_banner(doc, "Table of Contents & Report Roadmap")
    toc_rows = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating, Target, Stock Chart & Summary Table"],
        ["Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment (11 Risks)"],
        ["Section 2", "Company Overview & Business Model (Retail Home Improvement + FBM/ADG)"],
        ["Section 3", "Company History & Strategic Transformation (1921–2026 Complex Pro Pivot)"],
        ["Section 4", "Management Team, C-Suite Realignment (Sept–Nov 2026) & Corporate Governance"],
        ["Section 5", "Products, Merchandising Divisions, Private Brands & Pro Ecosystem"],
        ["Section 6", "Customers, Omnichannel Acceleration, Digital Loyalty & Go-to-Market"],
        ["Section 7", "Industry Overview, Housing Macro, Mortgage Lock-In & IEEPA Tariff Rulings"],
        ["Section 8", "Competitive Landscape, Home Depot Duopoly Benchmarking & TAM Sizing"],
        ["Section 9", "Financial Analysis, 5-Year Projection Assumptions & Capital Allocation"],
        ["Section 10", "Scenario Analysis (Bear / Base / Bull) & Sensitivity Drivers"],
        ["Section 11", "Multi-Methodology Valuation (WACC, EOY DCF, 5×5 Heatmaps, Peer Comps & Football Field)"],
        ["Appendices", "Appendix A: Full 3-Statement Model Tables | Appendix B: Data Sources | Appendix C: Disclosures"],
    ]
    add_data_table(doc, ["Section", "Contents"], toc_rows, col_widths=[1.25, 5.89], right_align_from=2, font_size=8.6)

    # Parse Task 1 & Task 3 Markdown sections
    t1_secs = parse_md_sections(RESEARCH_MD)
    t3_secs = parse_md_sections(VALUATION_MD)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CATALYSTS & RISK ASSESSMENT
    # =========================================================================
    add_section_banner(doc, "1. Investment Thesis, Catalysts & Comprehensive Risk Assessment")
    add_subhead(doc, "Core Investment Thesis — Quality Duopoly Compounder in a Transitional Year")
    add_body(
        doc,
        "We initiate coverage of Lowe's Companies, Inc. (NYSE: LOW) with a **HOLD** rating and a **12-month Price Target of $255.00** "
        "(blended raw intrinsic/relative value **$254.87**), representing **+7.8% price upside** from the November 27, 2026 official NYSE closing price of **$236.46** "
        "and roughly **+10.0% total expected return** inclusive of Lowe's **~2.1% forward dividend yield**. Our rating rests on three balanced analytical pillars:"
    )
    add_bullet(doc, "**Pillar 1 — Structural Duopoly Moat & Elite Retail Execution:** Under CEO Marvin Ellison's Total Home Strategy and Perpetual Productivity Improvement (PPI) framework, Lowe's core Retail Home Improvement segment (1,762 U.S. stores, 83% owned real estate) has delivered six consecutive positive comparable-sales quarters (+1.8% in Q3 FY26; +0.8% in 9M FY26) and expanded 9M FY26 segment operating margin +18 bps YoY to 13.17% despite muted housing turnover. Heavy, bulky building materials and next-day major appliance fulfillment permanently insulate Lowe's physical store network from pure-play e-commerce disruption.")
    add_bullet(doc, "**Pillar 2 — Complex Pro M&A (FBM + ADG) Unlocks $250B TAM at a Near-Term Margin & Leverage Cost:** Acquiring Artisan Design Group ($1.3B, June 2025) and Foundation Building Materials ($8.8B, October 2025) instantly adds >540 specialty branches and ~$7.7B of FY26E B2B Pro revenue, lifting consolidated Pro mix toward ~35.5% [ASSUMPTION] to counter Home Depot's SRS/GMS ecosystem. Yet integrating wholesale distribution brings structurally lower gross margins (~25%-27% vs. ~33.8% retail), $397M of annual purchase intangible amortization (~43 bps in FY26E), higher trade-credit receivables ($1.26B), and elevated gross financial debt ($37.5B; 3.07x Lease-Adjusted Debt/EBITDAR) that paused Lowe's historical share-buyback engine.")
    add_bullet(doc, "**Pillar 3 — Valuation Discount vs. Peers Is Warranted Near-Term Until Rates Thaw & Buybacks Return:** At 12.8x LTM EV/EBITDA and 18.3x FY27E GAAP P/E ($12.89 EPS), LOW trades at a 4.2x EV/EBITDA discount to Home Depot (17.0x) and a 1.9x discount to our 8-peer median (14.7x). However, with the 10-Year U.S. Treasury yield at 4.94% (driving our 7.96% gross-cap WACC), standalone Perpetuity DCF yields $243.96 (+3.2%). Unlocking BUY-level upside (>= +15%) requires either a market pullback below $220, a rate-driven thaw in existing-home sales, or clear December 2026 Investor Day proof of FBM/ADG cross-sell synergies pulling buybacks forward.")

    add_chart(doc, "chart_31_online_comp_acceleration.png",
              "Omnichannel Acceleration: Online Comp Contribution & Retail Comparable Sales (FY23A–Q3 FY26A)",
              "Lowe's FY25 10-K MD&A Footnote 1, Q3 FY26 10-Q MD&A Footnote 1 (online +17.4% YoY in Q3 FY26).")

    add_subhead(doc, "Dated Upcoming Catalysts (Next 12–18 Months)")
    cat_rows = [
        ["Dec 2026", "Lowe's Analyst & Investor Conference", "High", "Quantified FBM/ADG synergy targets, post-M&A operating margin goals, buyback resumption trigger"],
        ["Late Feb 2027", "Q4 FY2026 Earnings & FY2027 Guidance", "High", "Initial FY27E comp/margin outlook lapping $331M non-recurring FY26 IEEPA tariff refunds"],
        ["May 2027", "Q1 FY2027 Earnings (Spring Peak)", "Med-High", "Lawn & Garden sell-through, retail transaction count inflection, early Pro cross-sell traction"],
        ["Oct 2027", "$3.0B FY27 Bond Maturity Window", "Medium", "Organic FCF debt paydown driving Lease-Adj. Debt/EBITDAR toward management's 2.75x target"],
        ["H2 FY2027", "Expected Share Repurchase Resumption", "High", "Reactivation of $10.5B remaining authorization ($2.5B FY27E -> $4.5B-$5.5B/yr FY28E-30E) [ASSUMPTION]"],
    ]
    add_data_table(doc, ["Target Date", "Catalyst / Milestone", "Impact", "Key Analytical Items to Watch"],
                   cat_rows, col_widths=[1.05, 1.95, 0.72, 3.42], right_align_from=4, font_size=8.1)

    add_subhead(doc, "Comprehensive Risk Assessment (11 Distinct Risks Across 4 Categories)")
    render_md_block(doc, t1_secs.get("9. COMPREHENSIVE RISK ASSESSMENT", []))

    doc.add_page_break()

    # =========================================================================
    # SECTIONS 2–8: COMPANY 101 (VERBATIM TASK 1 PROSE + EMBEDDED CHARTS)
    # =========================================================================
    add_section_banner(doc, "2. Company Overview & Dual-Engine Business Model")
    render_md_block(doc, t1_secs.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Consolidated Revenue by Merchandise Division & Pro Wholesale Segment (FY2023A–FY2030E)",
              "Lowe's FY25 10-K (Note 3, Note 18), Q3 FY26 10-Q, internal draft Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Revenue by Geography — United States Core vs. FBM Canada Re-Entry (FY2023A–FY2030E)",
              "Lowe's FY25 10-K Note 3, Q3 FY26 10-Q Note 3 (post-RONA divestiture; FBM Canada closed Oct 2025), internal draft [ASSUMPTION].")

    add_section_banner(doc, "3. Company History & Strategic Transformation (1921–2026)")
    render_md_block(doc, t1_secs.get("2. COMPANY HISTORY & STRATEGIC TRANSFORMATION", []))
    add_chart(doc, "chart_06_pro_mix_and_branches.png",
              "Complex Pro Transformation: Specialty Branch Footprint & Consolidated Pro Mix (FY23A–FY30E)",
              "Lowe's FY25 10-K Note 1 & Note 2, Q3 FY26 10-Q, internal estimates [ASSUMPTION].")

    add_section_banner(doc, "4. Management Team, C-Suite Realignment & Corporate Governance")
    render_md_block(doc, t1_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_section_banner(doc, "5. Products, Merchandising Divisions & Pro Ecosystem")
    render_md_block(doc, t1_secs.get("4. PRODUCTS, MERCHANDISING & PRO ECOSYSTEM", []))

    add_section_banner(doc, "6. Customers, Omnichannel & Go-to-Market Strategy")
    render_md_block(doc, t1_secs.get("5. CUSTOMERS, OMNICHANNEL & GO-TO-MARKET", []))
    add_chart(doc, "chart_05_comparable_sales_and_ticket.png",
              "Retail Comparable Sales Inflection & Average Ticket Progression (FY2023A–FY2030E)",
              "Lowe's FY25 10-K MD&A, Q3 FY26 10-Q MD&A, Base Case draft model [ASSUMPTION].")

    add_section_banner(doc, "7. Industry Overview, Housing Macro & Tariff Dynamics")
    render_md_block(doc, t1_secs.get("6. INDUSTRY OVERVIEW & HOUSING MACRO DYNAMICS", []))

    add_section_banner(doc, "8. Competitive Landscape, Moat Assessment & TAM Opportunity")
    render_md_block(doc, t1_secs.get("7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT", []))
    add_chart(doc, "chart_17_peer_ebitda_vs_margin_scatter.png",
              "Peer Valuation Positioning: EV / LTM EBITDA vs. LTM GAAP EBITDA Margin (Nov 27, 2026)",
              "Yahoo Finance official closes 2026-11-27; LOW Q3 FY26 10-Q (excl. ASC 842 leases).")
    render_md_block(doc, t1_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", []))

    doc.add_page_break()

    # =========================================================================
    # SECTION 9: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & CAPITAL ALLOCATION
    # =========================================================================
    add_section_banner(doc, "9. Financial Analysis, 5-Year Projections & Capital Allocation")

    add_subhead(doc, "Historical Performance (FY2023A–LTM Q3 FY2026A) & FY2026E Guidance Anchor")
    add_body(
        doc,
        "Following the pandemic home-improvement surge (FY2022 net sales $97.1B including divested Canadian RONA operations and a 53rd week), "
        "Lowe's navigated two consecutive years of mortgage-driven comparable sales contraction (-4.7% in FY2023; -2.7% in FY2024), with revenue troughing at **$83,674 million** in FY2024. "
        "Crucially, Perpetual Productivity Improvement (PPI) initiatives protected profitability throughout the downturn — preserving a **12.51% GAAP operating margin** in FY2024 and **11.77%** in FY2025 even as Lowe's absorbed initial FBM/ADG acquisition costs. "
        "In **LTM Q3 FY2026**, consolidated net sales rebounded to **$92,375 million** (+10.4% vs. FY24 trough) with **$12,985 million** in GAAP EBITDA (14.1% margin) and **$7,990 million** in Levered Free Cash Flow (8.6% FCF margin; 119% net income conversion)."
    )
    add_body(
        doc,
        "Our **FY2026E Base Case** is calibrated directly to updated management guidance issued with Q3 FY2026 earnings on November 18, 2026: "
        "Net Sales **$92,542M** (vs. ~$92.5B guide), Retail Comps **+0.5%** (exact match), GAAP Operating Margin **11.1%** ($10,282M; exact match), "
        "Adjusted Operating Margin **11.5%** (exact match, excluding $397M FBM/ADG intangible amortization), Net Interest **$1,607M** (modeling conservative beginning-balance coupon on $39.9B FY25 gross debt vs. ~$1.5B net interest guide), "
        "Effective Tax Rate **24.5%** (exact match), GAAP Diluted EPS **$11.72** (vs. ~$11.75 guide), Adjusted Diluted EPS **$12.25** (exact match to $12.25 guide), and CapEx **$2,406M** (within <= $2.5B guide)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Consolidated Net Sales ($B) & YoY Growth Trajectory (FY2023A–FY2030E)",
              "Lowe's FY25 10-K, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_08_segment_margin_dissection.png",
              "9M FY2026 Segment Operating Margin Dissection: Core Retail Expansion vs. FBM/ADG Amort. Drag",
              "Lowe's Q3 FY26 Form 10-Q Segment Note & Non-GAAP Reconciliation (filed 2026-11-25).")

    add_subhead(doc, "5-Year Operating Forecast Assumptions (FY2026E–FY2030E) [ASSUMPTION]")
    add_bullet(doc, "**Revenue Trajectory (4.2% FY25–30E CAGR to $106.2B):** Retail Home Improvement grows from $84.8B (FY26E) to $96.6B (FY30E) as comparable sales accelerate from +0.5% (FY26E) to +2.5% (FY27E), +3.5% (FY28E-29E), and +3.0% (FY30E) alongside +5-7 net new stores/yr (1,762 -> 1,790 stores). Pro Wholesale Distribution (FBM + ADG) steps up to $7.70B in FY26E (first full 12M consolidation) and compounds at 5.7% annually to $9.63B by FY30E via cross-sell and branch expansion (545 -> 625 branches).")
    add_bullet(doc, "**Gross Margin Bridge (32.8% FY26E -> 33.2% FY30E):** Consolidated gross margin troughs at 32.8% in FY26E as full-year FBM/ADG wholesale mix (~26% GM) offsets ~$331M of non-recurring IEEPA tariff refunds. Over FY27E-30E, vendor procurement rebates across the combined $95B-$106B buy, private-brand penetration, shrink reduction, and supply-chain PPI lift consolidated gross margin gradually by +40 bps to 33.2%.")
    add_bullet(doc, "**SG&A Operating Leverage & Intangible Amortization Step-Down:** SG&A (including SBC of ~0.28%-0.29% of sales, strictly expensed) leverages -80 bps from 19.2% (FY26E) to 18.4% (FY30E) as comp volume returns and AI/store-labor PPI scales. Scheduled acquisition intangible amortization steps down from $397M in FY26E to $329M in FY27E-29E and $323M in FY30E (FY25 10-K Note 6). Consequently, consolidated GAAP EBIT margin recovers +140 bps from 11.1% (FY26E) to 12.5% (FY30E; 12.8% Adjusted EBIT margin — still conservatively ~90 bps below FY23's 13.4% pre-M&A peak).")
    add_bullet(doc, "**Working Capital, CapEx & Free Cash Flow:** Inventory days (DIO) improve modestly from 110 days (FY25A) to 103 days (FY30E) via PPI replenishment; Accounts Payable (DPO) holds near 63.0-64.5 days; and B2B trade Receivables stabilize at 5.0 DSO post-FBM/ADG. CapEx tapers from 2.6% of sales ($2.4B FY26E) to 2.4% ($2.55B FY30E), driving Levered FCF from **$7,299M (FY26E)** to **$9,835M (FY30E)** — over **$42.6 billion in cumulative 5-year Levered FCF**.")

    add_chart(doc, "chart_07_margin_trajectory.png",
              "Profitability Margin Profile: Gross, GAAP EBITDA, GAAP EBIT & Adj. EBIT (FY2023A–FY2030E)",
              "Lowe's FY25 10-K, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_09_sga_leverage_and_amortization.png",
              "PPI SG&A Operating Leverage & Scheduled Acquisition Intangible Amortization (FY23A–FY30E)",
              "Lowe's FY25 10-K Note 6, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_and_share_count.png",
              "GAAP vs. Adjusted Diluted EPS Compounding & Post-Deleveraging Share Reduction (FY23A–FY30E)",
              "Lowe's FY25 10-K, Q3 FY26 10-Q/8-K Guidance, Base Case draft model [ASSUMPTION].")

    add_subhead(doc, "Balance Sheet Rigor, Deleveraging & Capital Allocation Roadmap")
    add_body(
        doc,
        "Lowe's maintains **deeply negative GAAP shareholders' equity** (`$(6,408)M` as of Q3 FY2026) solely due to decades of retiring repurchased common stock (`$37.3B` repurchased across FY2021-FY2024 alone) rather than financial distress. "
        "Following the `$5.0B` September 2025 senior notes issuance and `$2.0B` FBM term loan, gross financial debt peaked at **`$39,921M`** at FY2025 year-end (`3.43x` Lease-Adjusted Debt/EBITDAR) before falling to **`$37,548M`** in Q3 FY2026 (`3.07x`) after repaying `$2,415M` of bond maturities from operating cash flow. "
        "Critically, we keep **`$4,467M` of ASC 842 operating lease liabilities** strictly separated from corporate financial debt in Enterprise Value and WACC so operating lease rent is never double-counted."
    )
    add_body(
        doc,
        "Across FY2026E-FY2028E, our model prioritizes organic debt reduction (`$37.5B` FY26E -> `$35.5B` FY27E -> `$34.5B` FY28E-30E) to bring Lease-Adjusted Debt/EBITDAR down to **`2.84x` in FY27E** and **`2.59x` in FY28E** — firmly below management's **`2.75x` investment-grade target** (`S&P BBB+ / Moody's Baa1 Stable`). "
        "Simultaneously, Lowe's preserves its **60+ year Dividend King streak** (`+4.5%` annual DPS growth, `$4.96 -> $5.92`, covered `2.7x-3.3x` by FCF) before re-accelerating share repurchases from `$450M` (FY26E) to `$2.5B` (FY27E) and `$4.5B-$5.5B/yr` (FY28E-30E), retiring ~62M shares and compounding GAAP Diluted EPS from `$11.72` (FY26E) to **`$18.11` (FY30E, 11.5% 4-year CAGR)**."
    )

    add_chart(doc, "chart_11_cash_flow_and_fcf.png",
              "Operating Cash Flow, CapEx & Levered Free Cash Flow Generation (FY2023A–FY2030E)",
              "Lowe's FY25 10-K, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_allocation.png",
              "Capital Allocation Pivot: FY25 $10.1B Pro M&A Pause -> H2 FY27E Buyback Resumption",
              "Lowe's FY25 10-K Cash Flows, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_deleveraging_trajectory.png",
              "Post-FBM Deleveraging Path vs. 2.75x Lease-Adjusted Debt/EBITDAR Target (FY23A–FY30E)",
              "Lowe's FY25 10-K, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")
    add_chart(doc, "chart_14_debt_maturity_schedule.png",
              "Senior Unsecured Debt & Term Loan Maturity Ladder (FY2026–FY2036+)",
              "Lowe's FY25 Form 10-K Note 8 ($39.8B principal maturities; $2.4B paid in 9M FY26).")
    add_chart(doc, "chart_15_dividend_king_coverage.png",
              "Dividend King Profile (60+ Years Consecutive Growth): Annual DPS & FCF Payout Ratio",
              "Lowe's FY25 10-K, Q3 FY26 10-Q, Base Case draft model [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 10: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    add_section_banner(doc, "10. Scenario Analysis (Bear / Base / Bull)")
    add_body(
        doc,
        "Our integrated Excel workbook incorporates a single dynamic `Case` switch (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`) that drives revenue growth, gross margin, SG&A leverage, CapEx, buyback resumption cadence, terminal growth (`g`), and exit EV/EBITDA multiples simultaneously across all 3-statement and DCF tabs (verified `0.00` Balance Sheet and Cash Flow checks across all three cases)."
    )
    scen_tbl_rows = [
        ["Bear Case (Case 1 — 25% Prob.)", "2.50%", "11.38%", "$97,617", "2.00% / 11.5x", "$179.31", "$203.37", "-14.0%"],
        ["Base Case (Case 2 — 55% Prob.)", "4.24%", "12.51%", "$106,198", "2.50% / 13.0x", "$243.96", "$254.87", "+7.8%"],
        ["Bull Case (Case 3 — 20% Prob.)", "6.07%", "13.78%", "$115,838", "3.00% / 14.5x", "$330.93", "$320.17", "+35.4%"],
        ["Probability-Weighted (100%)", "4.17%", "12.48%", "—", "2.48% / 12.9x", "$245.19", "$255.05", "+7.9%"],
    ]
    add_data_table(
        doc,
        ["Scenario", "FY25-30E Rev CAGR", "FY30E EBIT %", "FY30E Rev ($M)", "Term. g / Exit", "DCF Perp ($/sh)", "Blended ($/sh)", "vs. $236.46"],
        scen_tbl_rows,
        col_widths=[1.75, 0.78, 0.72, 0.82, 0.85, 0.78, 0.78, 0.66],
        bold_rows={1},
        total_rows={3},
        font_size=7.9,
        title="Table 10.1 - Bear / Base / Bull Scenario Operating & Valuation Summary [ASSUMPTION]",
        source="Lowe's Financial Model (Scenarios & Valuation Summary tabs, LibreOffice recalculated across Case 1/2/3)."
    )
    add_chart(doc, "chart_20_scenario_valuation_comparison.png",
              "Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value",
              "Internal draft model (Scenarios & Valuation Summary tabs) vs. $236.46 close on 2026-11-27 [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # SECTION 11: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =========================================================================
    add_section_banner(doc, "11. Multi-Methodology Valuation Analysis (WACC, EOY DCF, Comps & Target)")

    # WACC Build Table
    add_subhead(doc, "11.1 Gross-Capitalization WACC Build (7.96%)")
    wacc_rows = [
        ["Risk-Free Rate (Rf — 10Y U.S. Treasury ^TNX, Nov 27, 2026)", f"{float(wacc_ws['B6'].value)*100:.2f}%"],
        ["Equity Risk Premium (ERP — Damodaran / Kroll Benchmark) [ASSUMPTION]", f"{float(wacc_ws['B7'].value)*100:.2f}%"],
        ["Levered Equity Beta (Raw 0.81; Blume-Adj. 0.87 -> 0.90) [ASSUMPTION]", f"{float(wacc_ws['B8'].value):.2f}x"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{float(wacc_ws['B9'].value)*100:.2f}%"],
        ["Pre-Tax Marginal Cost of Debt (Rf + 75 bps BBB+/Baa1 Spread) [ASSUMPTION]", f"{float(wacc_ws['B13'].value)*100:.2f}%"],
        ["Marginal Corporate Tax Rate (Aligned to FY26E Guidance)", f"{float(wacc_ws['B14'].value)*100:.2f}%"],
        ["After-Tax Cost of Debt (Kd × (1 - Tax Rate))", f"{float(wacc_ws['B15'].value)*100:.2f}%"],
        ["Gross Capitalization Weights: Equity ($133.0B) / Gross Debt ($37.5B) / Pref ($0)", f"{float(wacc_ws['B23'].value)*100:.2f}% / {float(wacc_ws['B24'].value)*100:.2f}% / 0.00%"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_v*100:.2f}%"],
    ]
    add_data_table(doc, ["WACC Component (Gross-Cap E + D + P; Excl. ASC 842 Leases)", "Value"],
                   wacc_rows, col_widths=[5.54, 1.60], bold_rows={3, 6}, total_rows={8}, font_size=8.3,
                   source="Yahoo Finance (^TNX 2026-11-27), Q3 FY26 10-Q (S&P BBB+ / Moody's Baa1 Stable), WACC tab.")

    # DCF UFCF & Equity Bridge Table
    add_subhead(doc, "11.2 Explicit 5-Year EOY DCF Valuation (Perpetuity Growth & Exit Multiple)")
    add_body(
        doc,
        "Both explicit annual Unlevered Free Cash Flows (`t = 1.0, 2.0, 3.0, 4.0, 5.0`) and Terminal Values (`t = 5.0`) are discounted strictly at end-of-year (EOY) using our 7.96% gross-capitalization WACC. "
        "Stock-Based Compensation (`$268M-$287M/yr`) remains strictly expensed in GAAP EBIT and UFCF, and ASC 842 operating lease liabilities (`$4,467M`) are excluded from Gross Financial Debt (`$37,548M`) because lease rent is fully expensed in operating income. "
        "Under Perpetuity Growth (`g = 2.50%`), Terminal Value accounts for **78.5% of Implied Enterprise Value** (above the 50%-70% mature-company diagnostic rule of thumb); we retain our fundamental assumptions transparently without tuning WACC or `g` and cross-check via Exit Multiple (`13.0x` FY30E EBITDA -> **$258.57/sh**) and implied exit EV/EBITDA (**12.3x**, conservatively below LOW's current 12.8x multiple)."
    )

    ufcf_tbl = []
    for lbl, r, is_pct in [
        ("Consolidated Net Sales ($M)", 25, False),
        ("GAAP Operating Income / EBIT ($M — SBC Expensed)", 26, False),
        ("Less: Taxes on Operating Income (24.5%)", 28, False),
        ("NOPAT ($M)", 29, False),
        ("Plus: Total D&A (CF Basis, incl. COGS Depr.)", 30, False),
        ("Less: Capital Expenditures ($M)", 31, False),
        ("Plus/(Less): Working Capital Cash Flow ($M)", 32, False),
        ("Unlevered Free Cash Flow (UFCF, $M)", 33, False),
        ("Memo: GAAP EBITDA ($M)", 35, False),
        ("EOY Discount Factor (1 / (1 + 7.96%)^t)", 37, True),
        ("Present Value of Explicit UFCF ($M)", 38, False),
    ]:
        row_v = [lbl]
        for c in range(3, 9):
            val = dcf_ws.cell(r, c).value
            if isinstance(val, (int, float)):
                row_v.append(f"{val:.3f}" if is_pct else f"${val:,.0f}")
            else:
                row_v.append(str(val or "—"))
        ufcf_tbl.append(row_v)
    add_data_table(doc, ["DCF UFCF Schedule ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum"],
                   ufcf_tbl, col_widths=[2.64, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
                   bold_rows={1, 3, 8}, total_rows={7, 10}, font_size=7.8,
                   title="Table 11.1 - Explicit 5-Year Unlevered Free Cash Flow Projection (Base Case) [ASSUMPTION]",
                   source="Lowe's Financial Model (DCF!C25:H38, LibreOffice recalculated).")

    bridge_tbl = [
        ["Sum of PV of Explicit UFCF (FY26E–FY30E)", f"${dcf_ws['C42'].value:,.0f}", f"${dcf_ws['D42'].value:,.0f}"],
        ["Terminal Assumption (Perpetuity g / Exit Multiple)", f"{dcf_ws['C43'].value*100:.2f}%", f"{dcf_ws['D43'].value:.1f}x"],
        ["Undiscounted Terminal Value (EOY Year 5)", f"${dcf_ws['C44'].value:,.0f}", f"${dcf_ws['D44'].value:,.0f}"],
        ["Present Value of Terminal Value (EOY t = 5.0)", f"${dcf_ws['C46'].value:,.0f}", f"${dcf_ws['D46'].value:,.0f}"],
        ["Implied Enterprise Value ($M)", f"${dcf_ws['C47'].value:,.0f}", f"${dcf_ws['D47'].value:,.0f}"],
        ["  Diagnostic: TV % of EV | Cross-Check Implied Mult / g", f"{dcf_ws['C48'].value*100:.1f}% | {dcf_ws['C49'].value:.1f}x", f"{dcf_ws['D48'].value*100:.1f}% | {dcf_ws['D49'].value*100:.2f}%"],
        ["Less: Total Gross Financial Debt (Excl. ASC 842 Leases)", f"(${abs(dcf_ws['C50'].value):,.0f})", f"(${abs(dcf_ws['D50'].value):,.0f})"],
        ["Plus: Cash & Short-Term Investments (Q3 FY26 10-Q)", f"${dcf_ws['C52'].value:,.0f}", f"${dcf_ws['D52'].value:,.0f}"],
        ["Implied Equity Value ($M)", f"${dcf_ws['C53'].value:,.0f}", f"${dcf_ws['D53'].value:,.0f}"],
        ["Fully Diluted Shares (TSM, M)", f"{dcf_ws['C54'].value:.2f}M", f"{dcf_ws['D54'].value:.2f}M"],
        ["Implied Intrinsic Share Price ($/sh)", f"${dcf_perp:.2f}", f"${dcf_exit:.2f}"],
        ["Implied Upside vs. Current Price ($236.46)", f"{dcf_ws['C56'].value:+.1%}", f"{dcf_ws['D56'].value:+.1%}"],
    ]
    add_data_table(doc, ["Enterprise-to-Equity Valuation Bridge ($M, except per share)", "Perpetuity Growth", "Exit EV/EBITDA"],
                   bridge_tbl, col_widths=[4.34, 1.40, 1.40], bold_rows={3, 4, 8}, total_rows={10}, font_size=8.2,
                   title="Table 11.2 - DCF Enterprise-to-Equity Bridge (Base Case, WACC 7.96%)",
                   source="Lowe's Financial Model (DCF!C42:D56, LibreOffice recalculated).")

    add_chart(doc, "chart_19_dcf_ev_to_equity_waterfall.png",
              "Base Case DCF Waterfall: Enterprise Value to Implied Equity Value ($B)",
              "Lowe's Financial Model (DCF tab; WACC 7.96%, g 2.50%, EOY t=5.0) [ASSUMPTION].")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "DCF Sensitivity 2-Way Heatmap: Implied Share Price ($/sh) — WACC × Terminal Growth (g)",
              "Lowe's Financial Model (DCF!B59:F64, live SUMPRODUCT EOY sensitivity) [ASSUMPTION].")

    # Comparable Companies Table
    add_subhead(doc, "11.3 Comparable Company Analysis (8 Peers Synchronized to Nov 27, 2026 Close)")
    comps_tbl_rows = []
    for r in list(range(6, 14)) + [15, 16, 17, 18, 19, 21]:
        nm = str(cmp_ws.cell(r, 1).value)
        tk = str(cmp_ws.cell(r, 2).value or "")
        px = cmp_ws.cell(r, 3).value
        ev = cmp_ws.cell(r, 7).value
        ebm = cmp_ws.cell(r, 10).value
        evr = cmp_ws.cell(r, 11).value
        eveb = cmp_ws.cell(r, 12).value
        lpe = cmp_ws.cell(r, 13).value
        fpe = cmp_ws.cell(r, 14).value
        comps_tbl_rows.append([
            nm[:28], tk,
            f"${px:.2f}" if isinstance(px, (int, float)) else "—",
            f"${ev/1000:.1f}B" if isinstance(ev, (int, float)) else "—",
            f"{ebm*100:.1f}%" if isinstance(ebm, (int, float)) else "—",
            f"{evr:.2f}x" if isinstance(evr, (int, float)) else "—",
            f"{eveb:.1f}x" if isinstance(eveb, (int, float)) else "—",
            f"{lpe:.1f}x" if isinstance(lpe, (int, float)) else "—",
            f"{fpe:.1f}x" if isinstance(fpe, (int, float)) else "—",
        ])
    add_data_table(
        doc,
        ["Company", "Tkr", "Price", "EV", "EBITDA%", "EV/Rev", "EV/EB", "LTM P/E", "Fwd P/E"],
        comps_tbl_rows,
        col_widths=[1.88, 0.50, 0.66, 0.72, 0.68, 0.66, 0.66, 0.68, 0.70],
        right_align_from=2,
        bold_rows={8, 9, 11, 12},
        total_rows={10, 13},
        font_size=7.6,
        title="Table 11.3 - Home Improvement, Building Products & Big-Box Retail Peer Group (as of Nov 27, 2026)",
        source="Yahoo Finance official closes 2026-11-27; LOW Q3 FY26 10-Q (excl. ASC 842 leases) & FY27E GAAP EPS ($12.89)."
    )
    add_chart(doc, "chart_18_peer_multiples_comparison.png",
              "Peer Trading Multiples Comparison: EV / LTM EBITDA & Forward P/E (Nov 27, 2026)",
              "Yahoo Finance official closes 2026-11-27; LOW Q3 FY26 10-Q & Base Case FY27E EPS.")

    # Valuation Summary & Football Field
    add_subhead(doc, "11.4 Blended 12-Month Price Target & Valuation Football Field")
    vs_tbl_rows = []
    for r in range(13, 20):
        vs_tbl_rows.append([
            str(vs_ws.cell(r, 1).value),
            f"${vs_ws.cell(r, 2).value:.2f}",
            f"${vs_ws.cell(r, 3).value:.2f}",
            f"${vs_ws.cell(r, 4).value:.2f}",
            f"{vs_ws.cell(r, 5).value*100:.0f}%",
            f"${vs_ws.cell(r, 7).value:.2f}",
        ])
    add_data_table(
        doc,
        ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Wtd Base"],
        vs_tbl_rows,
        col_widths=[3.24, 0.78, 0.78, 0.78, 0.68, 0.88],
        bold_rows={0, 1, 2, 3},
        total_rows={4},
        font_size=8.0,
        title="Table 11.4 - Blended 12-Month Price Target Reconciliation (60% DCF / 40% Trading Comps)",
        source="Lowe's Financial Model (Valuation Summary tab). Rounded 12M Price Target: $255.00 (+7.8% vs. $236.46 -> HOLD)."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Valuation Football Field Summary — Multi-Methodology Implied Range vs. Current & Target Price",
              "Lowe's Financial Model (Valuation Summary tab) & Yahoo Finance (2026-11-27) [ASSUMPTION].")

    doc.add_page_break()

    # =========================================================================
    # APPENDICES: A. EXTENDED 3-STATEMENT TABLES | B. DATA SOURCES | C. DISCLOSURES
    # =========================================================================
    add_section_banner(doc, "Appendix A: Consolidated Financial Model Extracts (FY2023A–FY2030E)")

    app_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # All 9 cols including LTM Q3 26A
    app_hdrs = ["Line Item ($M / per share)", "FY23A", "FY24A", "FY25A", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    app_w = [2.10] + [0.56]*9

    def build_app_rows(ws, spec):
        out = []
        for lbl, r, mode in spec:
            row = [lbl]
            for c in app_cols:
                v = ws.cell(r, c).value
                if not isinstance(v, (int, float)):
                    row.append(str(v or "—"))
                elif mode == "usd":
                    row.append(f"{v:,.0f}")
                elif mode == "pct":
                    row.append(f"{v*100:.1f}%")
                elif mode == "eps":
                    row.append(f"${v:.2f}")
                elif mode == "mult":
                    row.append(f"{v:.2f}x")
            out.append(row)
        return out

    is_spec = [
        ("Net Sales", 6, "usd"), ("Cost of Sales", 8, "usd"), ("Gross Profit", 9, "usd"),
        ("  Gross Margin %", 10, "pct"), ("SG&A (incl. SBC)", 11, "usd"), ("D&A (IS Line)", 13, "usd"),
        ("GAAP EBIT", 14, "usd"), ("  GAAP EBIT %", 15, "pct"), ("Interest - Net", 16, "usd"),
        ("Pre-Tax Earnings", 17, "usd"), ("Income Tax Provision", 18, "usd"), ("GAAP Net Income", 20, "usd"),
        ("GAAP Diluted EPS", 24, "eps"), ("Adjusted Diluted EPS", 33, "eps"), ("GAAP EBITDA", 27, "usd"),
    ]
    add_data_table(doc, app_hdrs, build_app_rows(is_ws, is_spec), col_widths=app_w,
                   bold_rows={0, 2, 6, 14}, total_rows={11, 12}, font_size=7.0,
                   title="Table A.1 - Consolidated Income Statement (FY2023A–FY2030E Base Case)",
                   source="Lowe's FY25 10-K, Q3 FY26 10-Q, internal draft model (Income Statement tab) [ASSUMPTION].")

    cf_spec = [
        ("GAAP Net Income", 7, "usd"), ("Total D&A (CF Basis)", 8, "usd"), ("Share-Based Comp.", 10, "usd"),
        ("Working Capital Δ", 12, "usd"), ("Operating Cash Flow", 13, "usd"), ("Capital Expenditures", 16, "usd"),
        ("Acquisitions (Net)", 17, "usd"), ("Investing Cash Flow", 19, "usd"), ("Cash Dividends Paid", 22, "usd"),
        ("Share Repurchases", 23, "usd"), ("Net Debt Iss./(Repay)", 25, "usd"), ("Financing Cash Flow", 26, "usd"),
        ("Ending Cash", 27, "usd"), ("Levered FCF", 29, "usd"), ("  FCF Margin %", 30, "pct"),
    ]
    add_data_table(doc, app_hdrs, build_app_rows(cf_ws, cf_spec), col_widths=app_w,
                   bold_rows={4, 7, 11, 12}, total_rows={13}, font_size=7.0,
                   title="Table A.2 - Consolidated Statement of Cash Flows (FY2023A–FY2030E Base Case)",
                   source="Lowe's FY25 10-K, Q3 FY26 10-Q, internal draft model (Cash Flow Statement tab) [ASSUMPTION].")

    bs_hdrs = ["Balance Sheet ($M / x)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_spec = [
        ("Cash & Equivalents", 7, "usd"), ("Short-Term Inv.", 8, "usd"), ("Receivables - Net", 9, "usd"),
        ("Inventory - Net", 10, "usd"), ("Total Current Assets", 12, "usd"), ("PP&E - Net", 13, "usd"),
        ("Goodwill & Intang.", 16, "usd"), ("Total Assets", 19, "usd"), ("Accounts Payable", 25, "usd"),
        ("Total Current Liab.", 29, "usd"), ("Gross Financial Debt", 44, "usd"), ("ASC 842 Op. Leases", 47, "usd"),
        ("Total Liabilities", 35, "usd"), ("Shareholders' Deficit", 41, "usd"), ("Net Financial Debt", 46, "usd"),
        ("Lease-Adj Debt/EBITDAR", 51, "mult"), ("BS Check (= 0.00)", 43, "usd"),
    ]
    # Note: for Goodwill & Intangibles combined row, compute manually cleanly:
    bs_rows_built = build_app_rows(bs_ws, bs_spec)
    # Fix row 6 (Goodwill + Intangibles combined)
    bs_rows_built[6] = ["Goodwill + Intang. Net"] + [f"{(bs_ws.cell(16, c).value + bs_ws.cell(17, c).value):,.0f}" for c in app_cols]
    add_data_table(doc, bs_hdrs, bs_rows_built, col_widths=app_w,
                   bold_rows={4, 9, 10, 12, 13, 14}, total_rows={7, 15, 16}, font_size=7.0,
                   title="Table A.3 - Consolidated Balance Sheet & Leverage Summary (FY2023A–FY2030E Base Case)",
                   source="Lowe's FY25 10-K, Q3 FY26 10-Q, internal draft model (Balance Sheet tab). BS Check = 0.00 all periods.")

    # Appendix B: Data Sources with Clickable Hyperlinks
    add_section_banner(doc, "Appendix B: Primary Data Sources & SEC EDGAR References")
    links = [
        ("Lowe's Companies, Inc. FY2025 Form 10-K (Ended Jan 30, 2026; Filed Mar 23, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000029/low-20260130.htm"),
        ("Lowe's Companies, Inc. Q3 FY2026 Form 10-Q (Ended Oct 30, 2026; Filed Nov 25, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000130/low-20261030.htm"),
        ("Lowe's Companies, Inc. Q3 FY2026 Earnings Release (Form 8-K Ex. 99.1; Filed Nov 18, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000126/exhibit991-10302026.htm"),
        ("Lowe's Companies, Inc. 2026 Definitive Proxy Statement (DEF 14A; Filed Apr 16, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000056/low-20260415.htm"),
        ("Lowe's Form 8-K: Foundation Building Materials $8.8B Acquisition Agreement (Filed Aug 20, 2025)", "https://www.sec.gov/Archives/edgar/data/60667/000006066725000162/low-20250819.htm"),
        ("Lowe's Form 8-K: $5.0B Senior Notes Offering & Supplemental Indenture (Filed Sep 30, 2025)", "https://www.sec.gov/Archives/edgar/data/60667/000119312525224995/d24319d8k.htm"),
        ("Lowe's Form 8-K: Executive Officer Appointments — Pro/Stores/AI (Filed Sep 2, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000119/low-20260828.htm"),
        ("Lowe's Form 8-K: Executive Officer Transition — Merchandising & Supply Chain (Filed Nov 17, 2026)", "https://www.sec.gov/Archives/edgar/data/60667/000006066726000122/low-20261113.htm"),
        ("SEC EDGAR Company Filings Portal — Lowe's Companies, Inc. (CIK 0000060667)", "https://www.sec.gov/edgar/browse/?CIK=0000060667"),
    ]
    for title, url in links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(3)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.font.bold = True; rb.font.color.rgb = RGB_NAVY
        add_hyperlink(p, url, title)

    add_body(
        doc,
        "Market Data & Peer Feeds: Official closing share prices, 52-week ranges, 2-year historical daily returns (LOW, HD, S&P 500), "
        "10-Year U.S. Treasury yield (^TNX = 4.94%), and comparable peer multiples sourced from Yahoo Finance (yfinance) synchronized to November 27, 2026 official market close. "
        "All financial model schedules are archived in research/companies/LOW/models/LOW_Financial_Model_2026-11-30.xlsx.",
        size=8.8
    )

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_banner(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions.",
        "**Not Investment Advice:** This internal draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or derivative. Ratings (BUY >= +15%, HOLD -10% to +15%, SELL <= -10%) reflect standardized internal quantitative thresholds strictly for draft analytical framing.",
        "**Data Integrity, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted directly from Lowe's Companies, Inc. SEC EDGAR filings (FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Form 8-K, and 2026 DEF 14A). GAAP and Non-GAAP metrics (specifically acquisition intangible amortization exclusions and SBC expensing) are explicitly separated and reconciled throughout. All forward projections, synergy estimates, market-share figures, and valuation weights represent illustrative analyst assumptions ([ASSUMPTION]) subject to human verification.",
        "**Internal Analyst Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst Review: [PENDING]  |  Draft Date: November 30, 2026."
    ]
    for d in disclosures:
        add_bullet(doc, d, symbol="▪ ", size=8.6, space_after=4.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {fig_counter} embedded figures!")


if __name__ == "__main__":
    build_report()
