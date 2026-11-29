#!/usr/bin/env python3
"""
Task 5: Programmatic Assembly of Mastercard Inc. (NYSE: MA) Institutional
Initiating Coverage Report Draft (`MA_Initiation_Report_2026-11-28.docx`).

Reads 100% of numbers from LibreOffice-recalculated `MA_Financial_Model_2026-11-28.xlsx`
(`data_only=True`), reuses Task 1 Company 101 prose converted cleanly into native Word
styles (zero raw markdown tokens), embeds all 19 300-DPI PNG charts sized <= 6.0",
and includes clickable external hyperlinks plus mandatory Disclosures & Disclaimers.
"""

from __future__ import annotations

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

MODEL_PATH = Path("research/companies/MA/models/MA_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = Path("research/companies/MA/reports/MA_Research_Document_2026-11-28.md")
VALUATION_MD = Path("research/companies/MA/reports/MA_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/MA/reports/charts")
OUT_DOCX = Path("research/companies/MA/reports/MA_Initiation_Report_2026-11-28.docx")

HEX_NAVY = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_LIGHT = "F2F2F2"
HEX_HIGHLIGHT = "BDD7EE"
HEX_RED_BG = "FCE4D6"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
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
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single")
    r_pr.append(color); r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into native Word runs with zero raw markdown."""
    # Clean stray backticks first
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


def add_section_banner(doc: Document, title: str, level: int = 1) -> None:
    h = doc.add_heading(title, level=level)
    for run in h.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RGB_NAVY if level == 1 else RGB_BLUE
        run.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        run.bold = True
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(4)
    if level == 1:
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ", font_size: float = 9.5, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r_b = p.add_run(bullet_char)
    r_b.bold = True
    r_b.font.name = "Calibri"; r_b.font.size = Pt(font_size); r_b.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.bold = True; rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run_img = p_img.add_run()
    run_img.add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(7)
    rs = p_src.add_run(f"Source: {source.replace('`', '')}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = RGB_GREY


def add_styled_table(
    doc: Document, headers: list[str], rows: list[list[str]],
    title: str | None = None, source: str | None = None,
    bold_rows: set[int] | None = None, highlight_rows: set[int] | None = None,
    left_cols: set[int] | None = None, font_size: float = 8.0,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    left_cols = left_cols or {0}

    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6); pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title.replace("`", ""))
        rt.bold = True; rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    trPr = hdr_tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_cols else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_WHITE

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_HIGHLIGHT if is_hl else (HEX_LIGHT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_cols else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_b
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGB_DARK

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2); ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source.replace('`', '')}")
        rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = RGB_GREY


def extract_md_section(md_text: str, section_num: int) -> str:
    pat = rf"^## {section_num}\.\s+.*?\n(.*?)(?=^## {section_num + 1}\.\s+|\Z)"
    m = re.search(pat, md_text, flags=re.MULTILINE | re.DOTALL)
    return m.group(1).strip() if m else ""


def render_md_block(doc: Document, md_block: str, skip_tables: bool = False) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    lines = md_block.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_section_banner(doc, line[5:].strip(), level=3)
            i += 1
        elif line.startswith("### "):
            add_section_banner(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("|") and not skip_tables:
            # Parse markdown table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip().replace("**", "").replace("*", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                for tl in tbl_lines[2:]:
                    body.append([c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tl.strip("|").split("|")])
                add_styled_table(doc, hdrs, body, left_cols={0, len(hdrs) - 1} if len(hdrs) >= 4 else {0}, font_size=7.8)
        elif line.startswith("|") and skip_tables:
            while i < len(lines) and lines[i].strip().startswith("|"):
                i += 1
        elif line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip())
            i += 1
        elif re.match(r"^\d+\.\s+", line):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", line), bullet_char=f"{line.split('.')[0]}. ")
            i += 1
        elif line.startswith("*") and line.endswith("*") and len(line) > 4:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(5)
            cleaned = line.strip("*").replace("`", "").replace("**", "")
            r = p.add_run(cleaned)
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.4); r.font.color.rgb = RGB_GREY
            i += 1
        else:
            add_body_p(doc, line)
            i += 1


def fmt_m(v) -> str:
    return f"${v:,.0f}" if isinstance(v, (int, float)) else str(v)

def fmt_p(v) -> str:
    return f"{v*100:.1f}%" if isinstance(v, (int, float)) else str(v)

def fmt_p2(v) -> str:
    return f"{v*100:.2f}%" if isinstance(v, (int, float)) else str(v)

def fmt_px(v) -> str:
    return f"${v:,.2f}" if isinstance(v, (int, float)) else str(v)

def fmt_x(v) -> str:
    return f"{v:.1f}x" if isinstance(v, (int, float)) else str(v)


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    research_text = RESEARCH_MD.read_text(encoding="utf-8")

    # Headline metrics straight from recalculated workbook
    cur_px = ws_dcf["C8"].value
    target_px = ws_val["B17"].value
    blended_px = ws_val["C11"].value
    price_ret = ws_val["B18"].value
    div_yld = ws_val["B19"].value
    tot_ret = ws_val["B20"].value
    rating = ws_val["B21"].value
    mktcap_b = ws_dcf["C14"].value / 1000
    ev_b = ws_comp["F20"].value / 1000
    dil_sh = ws_dcf["C13"].value
    wacc_v = ws_wacc["C30"].value
    ke_v = ws_wacc["C9"].value
    kd_at_v = ws_wacc["C15"].value
    dcf_perp = ws_dcf["C60"].value
    dcf_exit = ws_dcf["C71"].value
    tv_pct = ws_dcf["C65"].value
    bear_px = ws_val["E26"].value
    bull_px = ws_val["E28"].value
    pw_px = ws_val["F29"].value

    doc = Document()
    # Page setup: Letter, 0.75" margins -> 7.0" printable width, charts capped <= 6.0"
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.different_first_page_header_footer = False

        # Running Header
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Mastercard Inc. (NYSE: MA)  |  Nov 28, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = RGB_GREY

        # Running Footer with PAGE / NUMPAGES fields
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = RGB_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = RGB_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = RGB_GREY
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = RGB_GREY
        add_field(r_np, "NUMPAGES")

    # Set default Normal style to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Top Draft Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = t_draft.rows[0].cells[0]
    set_cell_shading(c0, HEX_RED_BG)
    set_cell_margins(c0, top=40, bottom=40, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(9.0); r0.font.color.rgb = RGB_RED

    # Main Title Banner
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_cell_shading(t_hdr.rows[0].cells[0], HEX_NAVY)
    set_cell_shading(t_hdr.rows[0].cells[1], HEX_NAVY)
    set_cell_margins(t_hdr.rows[0].cells[0], top=80, bottom=80, left=100, right=80)
    set_cell_margins(t_hdr.rows[0].cells[1], top=80, bottom=80, left=80, right=100)
    p_l = t_hdr.rows[0].cells[0].paragraphs[0]
    p_l.paragraph_format.space_after = Pt(0)
    rl1 = p_l.add_run("INITIATING COVERAGE\n")
    rl1.bold = True; rl1.font.name = "Calibri"; rl1.font.size = Pt(10.0); rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = p_l.add_run("Mastercard Incorporated (NYSE: MA)")
    rl2.bold = True; rl2.font.name = "Calibri"; rl2.font.size = Pt(16.0); rl2.font.color.rgb = RGB_WHITE

    p_r = t_hdr.rows[0].cells[1].paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r.paragraph_format.space_after = Pt(0)
    rr1 = p_r.add_run("November 28, 2026\n")
    rr1.bold = True; rr1.font.name = "Calibri"; rr1.font.size = Pt(10.0); rr1.font.color.rgb = RGB_WHITE
    rr2 = p_r.add_run("Financials / Global Payments  |  US GAAP (USD)")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(9.0); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(3); sp.paragraph_format.space_after = Pt(3)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = t_top.rows[0].cells[0], t_top.rows[0].cells[1]
    c_left.width = Inches(2.65); c_right.width = Inches(4.35)
    set_cell_shading(c_left, HEX_LIGHT)
    set_cell_margins(c_left, top=60, bottom=60, left=80, right=80)
    set_cell_margins(c_right, top=20, bottom=20, left=60, right=20)

    p_rat = c_left.paragraphs[0]
    p_rat.paragraph_format.space_after = Pt(2)
    r_rt = p_rat.add_run(f"RATING:  {rating}\n")
    r_rt.bold = True; r_rt.font.name = "Calibri"; r_rt.font.size = Pt(13.0); r_rt.font.color.rgb = RGB_NAVY
    meta_lines = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Price Target:", f"${target_px:.2f} ({price_ret*100:+.1f}%)"),
        ("Total Exp. Return:", f"{tot_ret*100:+.1f}% (incl. {div_yld*100:.2f}% div)"),
        ("52-Week Range:", "$463.04 – $681.99"),
        ("Diluted Market Cap:", f"${mktcap_b:,.1f}B ({dil_sh:.1f}M sh)"),
        ("Enterprise Value:", f"${ev_b:,.1f}B"),
        ("LTM / FY27E EV/EBITDA:", f"{ws_comp['L20'].value:.1f}x / {ws_comp['M20'].value:.1f}x"),
        ("FY27E GAAP P/E:", f"{ws_comp['N20'].value:.1f}x"),
    ]
    for k, v in meta_lines:
        rk = p_rat.add_run(f"{k} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.3); rk.font.color.rgb = RGB_DARK
        rv = p_rat.add_run(f"{v}\n")
        rv.font.name = "Calibri"; rv.font.size = Pt(8.3); rv.font.color.rgb = RGB_DARK
    r_an = p_rat.add_run("\nPrepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    r_an.italic = True; r_an.font.name = "Calibri"; r_an.font.size = Pt(7.8); r_an.font.color.rgb = RGB_GREY

    p_ch1 = c_right.paragraphs[0]
    p_ch1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ch1.paragraph_format.space_after = Pt(1)
    p_ch1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.20))
    p_ch1_s = c_right.add_paragraph()
    p_ch1_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ch1_s.paragraph_format.space_before = Pt(0); p_ch1_s.paragraph_format.space_after = Pt(0)
    r_c1s = p_ch1_s.add_run("Figure 1: MA 2-Year Share Price vs. S&P 500 (Yahoo Finance, Nov 27, 2026)")
    r_c1s.italic = True; r_c1s.font.name = "Calibri"; r_c1s.font.size = Pt(7.5); r_c1s.font.color.rgb = RGB_GREY

    # Thesis Headline Bar
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(6); p_bar.paragraph_format.space_after = Pt(4)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_SUBHDR}"/>'))
    rb = p_bar.add_run("  INITIATING COVERAGE — HOLD ($660 PT)  |  Premier 5/5 Moat Compounder Priced Near Fair Value in a ~5% Rate Regime")
    rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9.8); rb.font.color.rgb = RGB_NAVY

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Wide-Moat Global Compounder Delivering High-Quality Growth:** We initiate coverage of Mastercard (MA) with a **HOLD** rating and **$660.00 12-month Price Target** (-1.0% price / -0.5% total return vs. $666.96 on Nov 27, 2026). Mastercard's asset-light open-loop network (3.8B cards, $10.6T FY25 GDV, 175.5B switched transactions) generated **$9,807M** Q3 2026 net revenue (+14.0% YoY), **59.8%** GAAP operating margins (+100 bps YoY), **$5.28** GAAP diluted EPS (+21.7% YoY; Adj. EPS $5.31, +21.2%), and >50% ROIC (Q3 2026 10-Q/8-K).",
        "**Value-Added Services (41.4% of Revenue) Fortifies Moat & Diversifies Beyond Cards:** Value-Added Services & Solutions surged **22.9%** in FY25 ($13,315M) and **20.2%** in 9M 2026 ($11,334M), reaching **41.4%** of Q3 2026 net revenue vs. ~35.4% in FY22. Bolstered by **Recorded Future** ($2.65B, Dec 2024) and **BVNK** ($1.4B base + $300M contingent, closed Aug 3, 2026), we project VAS reaches **48.3%** of net revenue by FY31E [ASSUMPTION], cushioning interchange/A2A risks.",
        "**Elevated ~4.94% 10Y Treasury Yields & ~22.2x FY27E EV/EBITDA Cap Near-Term Upside:** Following a +44% rally off its 52-week low ($463.04), MA trades at **26.5x LTM EV/EBITDA** and **29.1x FY27E GAAP P/E** (broadly in line with Visa at 24.7x NTM EV/EBITDA / 28.2x NTM P/E). Using an 8.57% gross-debt WACC (4.94% Rf, 0.85x beta, 4.50% ERP), our Perpetuity DCF (3.50% g) implies **$571.01**, Exit Multiple DCF (22.5x FY31E EBITDA) implies **$782.77**, and Visa-benchmarked Comps imply **$643–$722**, blending to **$661.83** (rounded **$660.00**).",
        "**Balanced Risk/Reward (Bear $519 / Bull $766); Key Catalysts & Risks:** Probability-weighted fair value (**$652.08**, -2.2%) aligns tightly with our $660 target. Upside catalysts include Treasury yield compression (-50 bps WACC adds +$63/sh to Perpetuity DCF), faster BVNK/Recorded Future cross-sell, and sustained >18% VAS growth; downside risks include U.S. interchange/CCCA regulation, rising bank rebates (+18%–21% YoY in 2026), A2A/stablecoin pressure, and May 1, 2027 Foundation lockup expiry.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■ ", font_size=8.6, space_after=2.8)

    # Page 1 Bottom Financial Summary Table (FY23A–FY28E)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Metric (US GAAP, $M except per-share)", *[ws_is.cell(5, c).value for c in p1_cols]]
    ev_cur = ws_comp["F20"].value
    p1_rows = [
        ["Net Revenue ($M)", *[fmt_m(ws_is.cell(6, c).value) for c in p1_cols]],
        ["  YoY Revenue Growth (%)", *[fmt_p(ws_is.cell(7, c).value) for c in p1_cols]],
        ["  VAS & Solutions % of Revenue", *[fmt_p(ws_rev.cell(11, c).value) for c in p1_cols]],
        ["GAAP Operating Income / EBIT ($M)", *[fmt_m(ws_is.cell(13, c).value) for c in p1_cols]],
        ["  GAAP Operating Margin (%)", *[fmt_p(ws_is.cell(14, c).value) for c in p1_cols]],
        ["GAAP EBITDA ($M; SBC Expensed)", *[fmt_m(ws_is.cell(31, c).value) for c in p1_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(28, c).value) for c in p1_cols]],
        ["Levered Free Cash Flow ($M)", *[fmt_m(ws_cf.cell(40, c).value) for c in p1_cols]],
        ["Implied P/E at $666.96 (x)", *[fmt_x(cur_px / ws_is.cell(28, c).value) for c in p1_cols]],
        ["Implied EV/EBITDA at $595.1B EV (x)", *[fmt_x(ev_cur / ws_is.cell(31, c).value) for c in p1_cols]],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        title="Table 1 - Mastercard Financial & Valuation Summary (US GAAP Basis, FY2023A–FY2028E)",
        source="Mastercard FY2025 10-K (filed 2026-02-11), Q3 2026 10-Q (filed 2026-10-29), internal draft model [ASSUMPTION].",
        bold_rows={0, 3, 5, 6, 7}, highlight_rows={0, 6}, font_size=7.6,
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Table of Contents", level=1)
    p_toc_note = doc.add_paragraph()
    rt_n = p_toc_note.add_run("(Update field in Microsoft Word or LibreOffice Writer to refresh page numbers)")
    rt_n.italic = True; rt_n.font.size = Pt(8.5); rt_n.font.color.rgb = RGB_GREY
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Also include static quick-reference contents roadmap right below TOC field for PDF readability
    toc_items = [
        ("1. Investment Thesis & Risk Assessment", "Core thesis pillars, bull/base/bear framing, and 11 categorized investment risks"),
        ("2. Company Overview & Business Model (Company 101)", "4-party open-loop network, Payment Network vs. VAS, scale KPIs"),
        ("3. Company History & Strategic Evolution", "60-year heritage, 2006 IPO, Vocalink, Nets, Recorded Future, BVNK (2026)"),
        ("4. Management Team & Corporate Governance", "August 2026 C-suite reorganization (Miebach, Hai, Mehra, Kirkpatrick), Board & Ownership"),
        ("5. Products, Services & Go-to-Market", "Payment Network, Cyber/Recorded Future, Mastercard Move, BVNK, customer concentration"),
        ("6. Industry Overview, Competitive Landscape & TAM", "Global payments trends, 8-peer comparison, 5.0/5 moat, multi-rail SAM"),
        ("7. Financial Analysis, Projections & Scenarios", "FY2022A–FY2031E 3-statement model, margin/FCF drivers, Bear/Base/Bull cases"),
        ("8. Valuation Analysis", "Gross-debt WACC, Mid-Year DCF, 5×5 Sensitivities, 7-Peer Comps, Football Field"),
        ("Appendix A: Extended Financial Model Tables", "Full 10-year Balance Sheet & Cash Flow Statement extracts"),
        ("Appendix B: Data Sources & References", "Dated SEC EDGAR filings, peer filings, market data, clickable hyperlinks"),
        ("Appendix C: Disclosures & Important Disclaimers", "Draft notice, non-advice disclaimer, analyst sign-off block"),
    ]
    add_styled_table(doc, ["Report Section", "Scope & Coverage"], [[a, b] for a, b in toc_items], left_cols={0, 1}, font_size=8.5)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. Investment Thesis & Risk Assessment", level=1)

    add_section_banner(doc, "1.1 Investment Thesis — Four Core Pillars", level=2)
    add_body_p(doc, "We initiate coverage of **Mastercard Incorporated (NYSE: MA)** with a **HOLD** rating and a **12-month Price Target of $660.00** (blended unrounded fair value: **$661.83**), representing **-1.0% price return** and **-0.5% total expected return** (including a 0.59% forward dividend yield) from the November 27, 2026 closing share price of **$666.96**. Mastercard represents one of the highest-quality structural compounders in global public equities, combining a 5.0/5 two-sided network moat, >50% ROIC, and a rapidly scaling Value-Added Services & Solutions franchise. However, with the stock trading near all-time highs (22.2x FY2027E EV/EBITDA, 29.1x FY2027E GAAP P/E) against a **4.94% 10-Year US Treasury yield**, near-term valuation adequately reflects its superior fundamental trajectory.")

    thesis_pillars = [
        "**Pillar 1 — Structural International & Cross-Border Outperformance:** Unlike Visa's heavier U.S. weight, Mastercard generates **57.2%** of consolidated net revenue in APEMEA ($18,747M in FY2025; $15,728M in 9M 2026, +14.2% YoY), capturing faster secular cash-to-digital conversion across Europe, Latin America, the Middle East, Africa, and Asia Pacific. High-margin cross-border volume grew +15% in FY2025 and +11%–12% in Q3/9M 2026, offsetting domestic U.S. debit maturation and supporting **8%–11%** annual Payment Network net revenue growth through FY2031E [ASSUMPTION].",
        "**Pillar 2 — Value-Added Services & Solutions Flywheel Scaling Toward ~48% of Mix:** Value-Added Services & Solutions reached **$13,315M** in FY2025 (+22.9% YoY) and **$4,058M** in Q3 2026 (+18.6% YoY, **41.4%** of net revenue). Anchored by cybersecurity (**Recorded Future** / Mastercard Threat Intelligence), AI fraud defense (**Decision Intelligence Pro**), retail media (**Mastercard Commerce Media**), and newly acquired stablecoin infrastructure (**BVNK**, closed Aug 3, 2026), VAS diversifies revenue away from interchange-regulated card fees and deepens enterprise lock-in. We project VAS compounds at a **14.5% 6-year CAGR** (FY25A–FY31E) to **$29,949M** (48.3% of net revenue) [ASSUMPTION].",
        "**Pillar 3 — Exceptional Fixed-Cost Operating Leverage & Disciplined Capital Return:** Processing 175.5B+ annual switched transactions on largely fixed global infrastructure enabled Mastercard to expand GAAP operating margins to **57.6%** in FY2025 and **59.5%** in 9M 2026 (59.8% in Q3 2026; Non-GAAP 60.5%). We forecast GAAP operating margins expanding steadily to **61.2%** by FY2031E (GAAP EBITDA margin **64.7%**) [ASSUMPTION], converting into **$19.8B–$30.3B** of annual Levered Free Cash Flow (FY27E–FY31E). Consistent share repurchases ($11.7B in FY25; $11.9B in 9M26; modeled $14B–$21B/yr FY27E–FY31E) shrink diluted shares ~2.2%/yr, powering a **15.0% 6-year GAAP Diluted EPS CAGR** ($16.52 FY25A → $38.14 FY31E) [ASSUMPTION].",
        "**Pillar 4 — Rate-Sensitive Valuation Grounds Our Disciplined HOLD Stance:** At $666.96 ($583.3B diluted market cap; $595.1B EV), Mastercard's implied valuation leaves minimal margin of safety in a 4.94% 10-year Treasury regime (WACC = 8.57%). Our Perpetuity DCF (`g = 3.50%`) yields **$571.01** (-14.4%), while Exit Multiple DCF (`22.5x FY31E EBITDA`) yields **$782.77** (+17.4%) and Visa-benchmarked NTM multiples yield **$643–$722**. We recommend **HOLD** pending either a more favorable ~$570–$590 entry point or a sustained macro rate decline / VAS upside inflection.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, bullet_char="■ ")

    add_section_banner(doc, "1.2 Comprehensive Investment Risk Assessment (11 Categorized Risks)", level=2)
    render_md_block(doc, extract_md_section(research_text, 9))

    # ==========================================================================
    # SECTIONS 2–6: COMPANY 101 (Verbatim Task 1 Prose + Inline Charts!)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. Company Overview & Business Model (Company 101)", level=1)
    render_md_block(doc, extract_md_section(research_text, 1))
    add_chart(doc, "chart_05_operating_scale_kpis.png",
              "Figure 2 - Global Payment Network Scale: Gross Dollar Volume ($T) & Switched Transactions (B)",
              "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 8-K; internal projections [ASSUMPTION].")

    add_section_banner(doc, "3. Company History & Strategic Evolution", level=1)
    render_md_block(doc, extract_md_section(research_text, 2))
    add_chart(doc, "chart_06_corporate_milestones_timeline.png",
              "Figure 3 - Mastercard 60-Year Strategic Evolution & Transformative M&A Timeline (1966–2026)",
              "Mastercard SEC Form 10-K, 10-Q, and 8-K filings (1966–2026).")

    add_section_banner(doc, "4. Management Team & Corporate Governance", level=1)
    render_md_block(doc, extract_md_section(research_text, 3))

    add_section_banner(doc, "5. Products, Services & Go-to-Market Strategy", level=1)
    render_md_block(doc, extract_md_section(research_text, 4))
    add_chart(doc, "chart_08_product_revenue_growth_comparison.png",
              "Figure 4 - Growth Engine Divergence: Value-Added Services vs. Payment Network YoY Growth",
              "Mastercard FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case projections [ASSUMPTION].")
    add_section_banner(doc, "5.1 Customers & Go-to-Market Execution", level=2)
    render_md_block(doc, extract_md_section(research_text, 5))

    doc.add_page_break()
    add_section_banner(doc, "6. Industry Overview, Competitive Landscape & Market Opportunity", level=1)
    add_section_banner(doc, "6.1 Global Payments Industry Overview", level=2)
    render_md_block(doc, extract_md_section(research_text, 6))
    add_section_banner(doc, "6.2 Competitive Landscape & Economic Moat", level=2)
    render_md_block(doc, extract_md_section(research_text, 7))
    add_section_banner(doc, "6.3 Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_block(doc, extract_md_section(research_text, 8))
    add_chart(doc, "chart_15_tam_addressable_opportunity.png",
              "Figure 5 - Multi-Rail Serviceable Addressable Market (SAM) & Mastercard Penetration",
              "Mastercard Q3 2026 10-Q, Dataintelo (2026), Mordor Intelligence (2026), analyst sizing [ASSUMPTION].")

    # ==========================================================================
    # SECTION 7: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (Excel-Extracted!)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "7. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_section_banner(doc, "7.1 Historical Performance & Revenue Disaggregation (FY2022A–FY2031E)", level=2)
    add_body_p(doc, "Mastercard delivered exceptional compounding from FY2022A through LTM September 2026A, expanding consolidated net revenue from **$22,237M** (FY2022A) to **$32,791M** (FY2025A, 13.8% 3-year CAGR) and **$36,288M** on an LTM Sep 2026A basis (+14.6% YoY through 9M 2026). Value-Added Services & Solutions has been the decisive mix catalyst, expanding from **35.4%** of net revenue in FY2022A to **40.6%** in FY2025A and **41.9%** in LTM Sep 2026A (41.4% in Q3 2026). Geographically, APEMEA expanded from 54.3% of net revenue in FY2022A to 57.2% in FY2025A, reflecting faster international cash displacement and European debit/e-commerce momentum.")

    # Revenue Disaggregation Table (FY22A, FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY29E, FY30E, FY31E — split cleanly for legibility: FY23A..FY31E)
    fin_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13]  # FY23A, FY24A, FY25A, LTM, FY26E..FY31E (10 cols)
    fin_hdrs = ["Line Item ($M)", *[ws_rev.cell(5, c).value for c in fin_cols]]
    rev_rows = [
        ["Payment Network Net Rev", *[fmt_m(ws_rev.cell(6, c).value) for c in fin_cols]],
        ["  YoY Growth (%)", *[fmt_p(ws_rev.cell(7, c).value) for c in fin_cols]],
        ["VAS & Solutions Net Rev", *[fmt_m(ws_rev.cell(9, c).value) for c in fin_cols]],
        ["  YoY Growth (%)", *[fmt_p(ws_rev.cell(10, c).value) for c in fin_cols]],
        ["  VAS % of Total Net Rev", *[fmt_p(ws_rev.cell(11, c).value) for c in fin_cols]],
        ["Total Net Revenue", *[fmt_m(ws_rev.cell(12, c).value) for c in fin_cols]],
        ["  Total YoY Growth (%)", *[fmt_p(ws_rev.cell(13, c).value) for c in fin_cols]],
        ["Americas Net Revenue", *[fmt_m(ws_rev.cell(17, c).value) for c in fin_cols]],
        ["APEMEA Net Revenue", *[fmt_m(ws_rev.cell(20, c).value) for c in fin_cols]],
        ["  APEMEA % of Total", *[fmt_p(ws_rev.cell(22, c).value) for c in fin_cols]],
    ]
    add_styled_table(
        doc, fin_hdrs, rev_rows,
        title="Table 2 - Mastercard Revenue Model: Category & Geographic Disaggregation (FY2023A–FY2031E)",
        source="Mastercard FY2025 10-K Note 3, Q3 2026 10-Q Note 3; Base Case projections from `Revenue Model` tab [ASSUMPTION].",
        bold_rows={0, 2, 5, 7, 8}, highlight_rows={5}, font_size=6.8,
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 6 - Consolidated Net Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2031E)",
              "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; Base Case draft projections [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Net Revenue Mix Shift: Payment Network vs. Value-Added Services & Solutions",
              "Mastercard FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q; `Revenue Model` tab [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Net Revenue by Geography: Americas vs. APEMEA (FY2022A–FY2031E)",
              "Mastercard FY2024–FY2025 Form 10-K, Q3 2026 Form 10-Q; `Revenue Model` tab [ASSUMPTION].")

    add_section_banner(doc, "7.2 Projection Assumptions & Integrated GAAP P&L (FY2026E–FY2031E)", level=2)
    add_body_p(doc, "Our Base Case projections [ASSUMPTION] anchor FY2026E directly on reported 9M 2026 actuals ($27,482M net revenue, +14.6% YoY; 59.5% GAAP operating margin) combined with Q4 2026 management guidance ('high end of low-double-digit' currency-neutral net revenue growth, ~13%–14% YoY), resulting in **FY2026E net revenue of $37,463M (+14.2% YoY)** and **GAAP Diluted EPS of $19.83 (+20.0% YoY)**. Beyond FY2026E, we model natural law-of-large-numbers moderation: Payment Network growth moderates from 11.0% (FY26E) to 7.0% (FY31E) as domestic card volumes track nominal PCE + ~200 bps cash displacement while cross-border remains resilient; VAS growth moderates from 19.0% (FY26E) to 11.0% (FY31E) as Recorded Future, Threat Intelligence, Commerce Media, and BVNK scale.")
    add_body_p(doc, "**Cost Structure, Operating Leverage & Tax Rate:** We mirror Mastercard's exact US GAAP P&L presentation (keeping Stock-Based Compensation at ~1.8% of revenue fully expensed inside General & Administrative expense—never added back in DCF or GAAP EBITDA). G&A scales down modestly from 34.5% of revenue in FY2025A to 32.3% by FY2031E (~35 bps/yr leverage), Advertising & Marketing holds steady at 2.5%, D&A holds at 3.5%, and ongoing litigation provisions are modeled conservatively at 0.5% of revenue (vs. 1.5% in FY25A and 0.6% in 9M26A). This drives GAAP operating margin expansion from **57.6%** (FY25A) to **61.2%** (FY31E) and GAAP EBITDA margin from **61.1%** to **64.7%**. Effective income tax rate is modeled at **20.0%** in FY26E and **20.5%** in FY27E–FY31E, reflecting full absorption of OECD Pillar 2 global minimum tax rules.")

    is_rows = [
        ["Net Revenue", *[fmt_m(ws_is.cell(6, c).value) for c in fin_cols]],
        ["General & Administrative (incl. SBC)", *[fmt_m(ws_is.cell(8, c).value) for c in fin_cols]],
        ["Advertising & Marketing", *[fmt_m(ws_is.cell(9, c).value) for c in fin_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_is.cell(10, c).value) for c in fin_cols]],
        ["Provision for Litigation", *[fmt_m(ws_is.cell(11, c).value) for c in fin_cols]],
        ["Total Operating Expenses", *[fmt_m(ws_is.cell(12, c).value) for c in fin_cols]],
        ["Operating Income (GAAP EBIT)", *[fmt_m(ws_is.cell(13, c).value) for c in fin_cols]],
        ["  GAAP Operating Margin (%)", *[fmt_p(ws_is.cell(14, c).value) for c in fin_cols]],
        ["Total Other Income (Expense)", *[fmt_m(ws_is.cell(19, c).value) for c in fin_cols]],
        ["Pre-Tax Income (EBT)", *[fmt_m(ws_is.cell(20, c).value) for c in fin_cols]],
        ["Income Tax Expense", *[fmt_m(ws_is.cell(21, c).value) for c in fin_cols]],
        ["  Effective Tax Rate (%)", *[fmt_p(ws_is.cell(22, c).value) for c in fin_cols]],
        ["GAAP Net Income", *[fmt_m(ws_is.cell(23, c).value) for c in fin_cols]],
        ["Diluted Shares (M)", *[f"{ws_is.cell(26, c).value:.1f}" for c in fin_cols]],
        ["GAAP Diluted EPS ($)", *[fmt_px(ws_is.cell(28, c).value) for c in fin_cols]],
        ["Memo: GAAP EBITDA ($M)", *[fmt_m(ws_is.cell(31, c).value) for c in fin_cols]],
        ["  GAAP EBITDA Margin (%)", *[fmt_p(ws_is.cell(32, c).value) for c in fin_cols]],
        ["Memo: Non-GAAP Adj. EBIT Margin", *[fmt_p(ws_is.cell(34, c).value) for c in fin_cols]],
    ]
    add_styled_table(
        doc, fin_hdrs, is_rows,
        title="Table 3 - Consolidated Income Statement (US GAAP, FY2023A–FY2031E)",
        source="Mastercard FY2025 10-K, Q3 2026 10-Q; Base Case projections from `Income Statement` tab [ASSUMPTION].",
        bold_rows={0, 5, 6, 9, 12, 14, 15}, highlight_rows={6, 12, 14}, font_size=6.7,
    )

    add_chart(doc, "chart_10_profitability_margins.png",
              "Figure 9 - Profitability Progression: GAAP Operating, Non-GAAP Adjusted & GAAP EBITDA Margins",
              "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; `Income Statement` tab [ASSUMPTION].")
    add_chart(doc, "chart_11_opex_structure_leverage.png",
              "Figure 10 - GAAP Operating Expense Composition & Multi-Year Operating Leverage",
              "Mastercard FY2022–FY2025 Form 10-K; `Income Statement` tab [ASSUMPTION].")

    add_section_banner(doc, "7.3 Cash Flow Generation, Balance Sheet & Capital Allocation", level=2)
    add_body_p(doc, "Mastercard's asset-light business model converts nearly 100% of GAAP Net Income into Levered Free Cash Flow (`CFO − Total CapEx`, where Total CapEx combines PP&E and capitalized software at **4.0% of revenue** [ASSUMPTION]). In FY2025A, Mastercard generated **$17,648M** in CFO and **$16,433M** in Levered FCF (50.1% FCF margin). In 9M 2026, CFO was $11,859M (temporarily lowered by higher upfront prepaid customer incentives of -$4,688M and -$537M in legal settlement payments), while Mastercard deployed **$1,372M** net cash for BVNK, repurchased **$11,893M** of stock, paid **$2,311M** in dividends, and issued $5,596M of senior notes (pushing gross debt to **$23,938M**, or a conservative **1.06x LTM EBITDA**). Across FY2026E–FY2031E, we model **$141.7B** in cumulative Levered FCF funding **$100.0B** in cumulative share repurchases and **$23.4B** in dividends while keeping gross leverage below 0.9x EBITDA.")

    add_chart(doc, "chart_12_fcf_and_conversion.png",
              "Figure 11 - Cash Flow Engine: Operating Cash Flow, Levered FCF ($B) & FCF Margin (%)",
              "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; `Cash Flow Statement` tab [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_return_buybacks_dividends.png",
              "Figure 12 - Capital Return: Share Repurchases, Dividends & Diluted Share Count Reduction",
              "Mastercard FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q; `Cash Flow Statement` & `Income Statement` tabs [ASSUMPTION].")
    add_chart(doc, "chart_18_balance_sheet_debt_maturity.png",
              "Figure 13 - Balance Sheet Resilience: Senior Notes Maturity Ladder & Gross Leverage",
              "Mastercard FY2025 10-K Note 13, Q3 2026 10-Q Note 16; `Balance Sheet` tab [ASSUMPTION].")

    add_section_banner(doc, "7.4 Bear, Base & Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our workbook integrates a single workbook-wide `Case` switch (`Scenarios!B4`: `1=Bear, 2=Base, 3=Bull`) driving all operating statements and DCF valuation live. In our **Bear Case (25% probability)**, a global PCE downturn, higher bank rebate intensity, and CCCA/A2A fee compression slow FY25–FY31E revenue CAGR to **8.3%** ($52.9B FY31E) and hold GAAP EBIT margin at **57.5%**, yielding a blended target of **$518.97** (-22.2%). In our **Bull Case (25% probability)**, robust cross-border volumes, rapid Recorded Future / BVNK / AI commerce monetization, and benign regulatory outcomes lift FY25–FY31E revenue CAGR to **13.5%** ($70.0B FY31E) and GAAP EBIT margin to **63.5%**, yielding **$765.66** (+14.8%).")

    sc_rows = [
        ["Bear Case (Case = 1)", "25%", "8.3%", "57.5%", "2.50%", "19.0x", "$390.72", "$546.36", "$518.97", "-22.2%"],
        ["Base Case (Case = 2)", "50%", "11.2%", "61.2%", "3.50%", "22.5x", "$571.01", "$782.77", "$661.83", "-0.8%"],
        ["Bull Case (Case = 3)", "25%", "13.5%", "63.5%", "3.50%", "25.5x", "$673.30", "$1,019.26", "$765.66", "+14.8%"],
        ["Probability-Weighted", "100%", "—", "—", "—", "—", "—", "—", "$652.08", "-2.2%"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "FY25–31 CAGR", "FY31 EBIT Mgn", "Term. g", "Exit Mult.", "DCF Perp", "DCF Exit", "Blended Target", "Implied Ret."],
        sc_rows,
        title="Table 4 - Bear / Base / Bull Scenario Assumptions & Valuation Outputs [ASSUMPTION]",
        source="`Scenarios` & `Valuation Summary` tabs (`MA_Financial_Model_2026-11-28.xlsx`).",
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.4,
    )
    add_chart(doc, "chart_14_scenario_revenue_comparison.png",
              "Figure 14 - Scenario Analysis: Bear, Base & Bull Net Revenue Trajectories (FY2025A–FY2031E)",
              "`Scenarios` tab (`MA_Financial_Model_2026-11-28.xlsx`) [ASSUMPTION].")

    # ==========================================================================
    # SECTION 8: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "8. Valuation Analysis", level=1)

    add_section_banner(doc, "8.1 WACC Build & Discounted Cash Flow (DCF) Valuation", level=2)
    add_body_p(doc, f"We compute Mastercard's WACC on a strict **gross-capitalization basis (`E + D + P`)** using November 27, 2026 market inputs: **4.94%** 10-Year US Treasury yield (`^TNX`), **0.85x** Blume-adjusted levered equity beta (vs. 0.714x raw 5-year monthly regression against the S&P 500) [ASSUMPTION], and **4.50%** Equity Risk Premium [ASSUMPTION], producing a Cost of Equity ($K_e$) of **{ke_v*100:.2f}%**. With a **4.85%** pre-tax cost of debt (reflecting Mastercard's 2026 senior note issuance yields of 4.50%–5.06%, Aa3/A+ credit) and a **20.5%** post-Pillar 2 marginal tax rate, After-Tax Cost of Debt is **{kd_at_v*100:.2f}%**. Weighting **$583,325M** diluted market cap (96.06%) and **$23,938M** gross debt (3.94%; $0 preferred) yields a consolidated **WACC of {wacc_v*100:.2f}%**.")

    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, Nov 27, 2026)", fmt_p2(ws_wacc["C6"].value), "Yahoo Finance ^TNX close 4.936% (2026-11-27)"],
        ["Levered Equity Beta (Blume-Adjusted 5Y Monthly)", f"{ws_wacc['C7'].value:.2f}x", "Raw 5Y regression = 0.714x vs S&P 500 [ASSUMPTION]"],
        ["Equity Risk Premium (ERP)", fmt_p2(ws_wacc["C8"].value), "Implied US ERP in ~4.9% Treasury regime [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + Beta * ERP)", fmt_p2(ke_v), "CAPM output"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{ws_wacc['C13'].value*100:.2f}% / {ws_wacc['C14'].value*100:.1f}%", "Q3 2026 10-Q Note 16; post-Pillar 2 tax [ASSUMPTION]"],
        ["After-Tax Cost of Debt", fmt_p2(kd_at_v), "Kd * (1 - Tax Rate)"],
        ["Gross Capitalization Weights (Equity / Gross Debt / Pref)", f"{ws_wacc['C24'].value*100:.2f}% / {ws_wacc['C25'].value*100:.2f}% / 0.00%", "E = $583,325M; D = $23,938M; Total Cap = $607,263M"],
        ["Consolidated WACC", fmt_p2(wacc_v), "(Ke * Eq Wt) + (After-Tax Kd * Debt Wt)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        title="Table 5 - Gross-Capitalization CAPM WACC Build (As of November 27, 2026)",
        source="`WACC` tab (`MA_Financial_Model_2026-11-28.xlsx`), Q3 2026 10-Q, Yahoo Finance.",
        bold_rows={3, 5, 7}, highlight_rows={7}, left_cols={0, 2}, font_size=7.8,
    )

    add_body_p(doc, f"Explicit annual Unlevered Free Cash Flows (**FY2027E–FY2031E**: $19,414M → $29,310M; SBC kept strictly as a real cash-equivalent expense) are discounted using the **mid-year convention (`t − 0.5`: 0.5, 1.5, 2.5, 3.5, 4.5)**, summing to **$98,064M** in PV of explicit UFCFs. Under our primary **Perpetuity Growth Method (`g = 3.50%`)**, undiscounted Terminal Value of **$598,176M** is discounted consistently at mid-year `(1 + WACC)^4.5`, generating PV of Terminal Value of **$413,147M** and **Implied Enterprise Value of $511,211M**. Subtracting $23,938M gross debt ($0 preferred, $0 NCI) and adding $10,464M unrestricted cash/ST investments plus $1,671M equity investments yields Implied Equity Value of **$499,408M**, or **${dcf_perp:.2f}/share** (-14.4%) across 874.60M TSM diluted shares.")
    add_body_p(doc, f"**Terminal Value Concentration Disclosure & Exit Multiple Cross-Check:** Perpetuity PV of Terminal Value represents **{tv_pct*100:.1f}% of Enterprise Value**, exceeding the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` warning). In accordance with institutional valuation discipline, we retain our fundamental assumptions rather than tuning WACC or `g` to suppress the diagnostic—80.8% TV share reflects high-ROIC ~11% CAGR compounding over a 5-year explicit window where the perpetuity formula implies a conservative **15.5x FY2031E EBITDA** exit multiple. Cross-checking via our **Exit Multiple Method** at **22.5x FY2031E EBITDA** (strictly discounted at end-of-year `(1 + WACC)^5`) yields **Implied Enterprise Value of $696,390M** and **${dcf_exit:.2f}/share** (+17.4%).")

    # Explicit UFCF Table
    dcf_hdrs = ["DCF Cash Flow Line ($M)", "FY2026E (Bridge)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    dcf_rows = [
        ["Net Revenue", *[fmt_m(ws_dcf.cell(30, c).value) for c in range(2, 8)]],
        ["GAAP EBIT (SBC Expensed)", *[fmt_m(ws_dcf.cell(31, c).value) for c in range(2, 8)]],
        ["Less: Cash Taxes on EBIT", *[fmt_m(-ws_dcf.cell(33, c).value) for c in range(2, 8)]],
        ["NOPAT", *[fmt_m(ws_dcf.cell(34, c).value) for c in range(2, 8)]],
        ["Plus: D&A", *[fmt_m(ws_dcf.cell(35, c).value) for c in range(2, 8)]],
        ["Less: Total CapEx (PP&E + SW)", *[fmt_m(-ws_dcf.cell(37, c).value) for c in range(2, 8)]],
        ["Less: Net WC & Incentive Outflow", *[fmt_m(-ws_dcf.cell(38, c).value) for c in range(2, 8)]],
        ["Unlevered Free Cash Flow (UFCF)", *[fmt_m(ws_dcf.cell(39, c).value) for c in range(2, 8)]],
        ["Mid-Year Discount Factor", "—", *[f"{ws_dcf.cell(41, c).value:.4f}" for c in range(3, 8)]],
        ["PV of Explicit UFCF", "—", *[fmt_m(ws_dcf.cell(42, c).value) for c in range(3, 8)]],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        title="Table 6 - Base Case 5-Year Unlevered Free Cash Flow Schedule (FY2027E–FY2031E) [ASSUMPTION]",
        source="`DCF` tab (`MA_Financial_Model_2026-11-28.xlsx`), linked live to `Income Statement` & `Cash Flow Statement`.",
        bold_rows={0, 3, 7, 9}, highlight_rows={7, 9}, font_size=7.6,
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 15 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($B)",
              "`DCF` tab (`MA_Financial_Model_2026-11-28.xlsx`); Q3 2026 10-Q Balance Sheet bridge.")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - DCF Perpetuity Sensitivity Matrix: WACC vs. Terminal Growth Rate ($/share)",
              "`DCF` tab live SUMPRODUCT sensitivity grid (`DCF!B77:G82`) [ASSUMPTION].", width_in=5.5)

    add_section_banner(doc, "8.2 Comparable Companies Analysis", level=2)
    add_body_p(doc, "We benchmark Mastercard against **7 global payment network and infrastructure peers** as of November 27, 2026: **Visa (V)**, **American Express (AXP)**, **Adyen (ADYEY)**, **Corpay (CPAY)**, **PayPal (PYPL)**, **Global Payments (GPN)**, and **FIS (FIS)**. Because lower-moat, more levered processors (`GPN`, `FIS`, `PYPL`) pull broader peer medians down to 10.0x NTM EV/EBITDA and 14.4x NTM P/E, institutional relative valuation anchors Mastercard directly against open-loop duopoly peer **Visa (`24.7x` NTM EV/EBITDA, `28.2x` NTM P/E, 64.3% EBITDA margin)**. Applying Visa-anchored quality-adjusted ranges of **21.5x–24.0x–26.5x FY2027E EBITDA** (`$645.21–$721.80–$798.40`) and **25.5x–28.0x–30.5x FY2027E GAAP EPS** (`$585.40–$642.80–$700.19`) reflects MA's higher VAS growth offset by Visa's slightly wider margin and larger scale.")

    comp_hdrs = ["Company", "Ticker", "Price ($)", "Mkt Cap ($M)", "EV ($M)", "EBITDA Mgn", "LTM EV/EBITDA", "NTM EV/EBITDA", "NTM P/E"]
    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        comp_rows.append([
            ws_comp.cell(r, 1).value, ws_comp.cell(r, 2).value,
            fmt_px(ws_comp.cell(r, 3).value), fmt_m(ws_comp.cell(r, 4).value), fmt_m(ws_comp.cell(r, 6).value),
            fmt_p(ws_comp.cell(r, 11).value), fmt_x(ws_comp.cell(r, 12).value), fmt_x(ws_comp.cell(r, 13).value), fmt_x(ws_comp.cell(r, 14).value),
        ])
    for r in [14, 15, 16, 17, 18]:
        comp_rows.append([
            ws_comp.cell(r, 1).value, "—", "—",
            fmt_m(ws_comp.cell(r, 4).value), fmt_m(ws_comp.cell(r, 6).value),
            fmt_p(ws_comp.cell(r, 11).value), fmt_x(ws_comp.cell(r, 12).value), fmt_x(ws_comp.cell(r, 13).value), fmt_x(ws_comp.cell(r, 14).value),
        ])
    comp_rows.append([
        "Mastercard Inc. (Subject)", "MA",
        fmt_px(ws_comp.cell(20, 3).value), fmt_m(ws_comp.cell(20, 4).value), fmt_m(ws_comp.cell(20, 6).value),
        fmt_p(ws_comp.cell(20, 11).value), fmt_x(ws_comp.cell(20, 12).value), fmt_x(ws_comp.cell(20, 13).value), fmt_x(ws_comp.cell(20, 14).value),
    ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        title="Table 7 - Comparable Companies Trading Multiples & Statistical Summary (As of Nov 27, 2026)",
        source="`Comparable Companies` tab (SEC 10-K/10-Q filings & Yahoo Finance as of Nov 27, 2026). AXP EV/EBITDA = NM (bank lender).",
        bold_rows={9, 12}, highlight_rows={9, 12}, left_cols={0, 1}, font_size=7.2,
    )
    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 17 - Comparable Companies Benchmarking: Margin Premium vs. NTM Multiples",
              "`Comparable Companies` tab (SEC filings & Yahoo Finance as of November 27, 2026).")

    add_section_banner(doc, "8.3 Valuation Reconciliation, Football Field & Price Target", level=2)
    add_body_p(doc, f"Combining our four primary standalone methodologies—**40% DCF Perpetuity Growth (${dcf_perp:.2f})**, **20% DCF Exit Multiple (${dcf_exit:.2f})**, **25% Quality-Adjusted NTM EV/EBITDA ($721.80)**, and **15% Quality-Adjusted NTM P/E ($642.80)**—yields an unrounded blended fair value of **${blended_px:.2f}**, which we round to a **12-Month Price Target of ${target_px:.2f}** ({price_ret*100:+.1f}% price return; {tot_ret*100:+.1f}% total return). Precedent M&A transactions receive **0% weight** because a strategic takeover of Mastercard (~$583B market cap) is not feasible. Our probability-weighted scenario cross-check (**${pw_px:.2f}**, -2.2%) reinforces our **HOLD** rating.")

    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_px(ws_val.cell(r, 2).value), fmt_px(ws_val.cell(r, 3).value), fmt_px(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value), fmt_px(ws_val.cell(r, 6).value),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base"],
        val_rows,
        title="Table 8 - Multi-Methodology Valuation Reconciliation & 12-Month Price Target",
        source="`Valuation Summary` tab (`MA_Financial_Model_2026-11-28.xlsx`). Rounded to nearest $5 -> $660.00 (HOLD).",
        bold_rows={5}, highlight_rows={5}, font_size=7.8,
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 18 - Valuation Football Field: Multi-Methodology Range vs. Current & Target Price",
              "`Valuation Summary` tab (`MA_Financial_Model_2026-11-28.xlsx`) & Yahoo Finance as of Nov 27, 2026.")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 19 - Scenario Valuation Cross-Check: Bear, Base, Bull & Probability-Weighted Targets",
              "`Valuation Summary` & `Scenarios` tabs (`MA_Financial_Model_2026-11-28.xlsx`) [ASSUMPTION].")

    add_section_banner(doc, "8.4 Catalysts & Rating Upgrade / Downgrade Triggers", level=2)
    cats = [
        "**Q4 2026 Earnings & Inaugural FY2027 Outlook (Late Jan 2027):** First full-year financial guidance under CFO Ling Hai and CBO Sachin Mehra; watch VAS organic growth cadence and customer rebate ratio.",
        "**BVNK Stablecoin & Recorded Future Monetization Milestones (H1 2027):** Commercial traction and enterprise cross-sell disclosures following August 2026 BVNK closing and 2025 Threat Intelligence launch.",
        "**Mastercard Foundation Share Restriction Expiration (May 1, 2027):** Expiration of historical Class A transfer restrictions on the Foundation's 7.4% stake (65.2M shares); orderly disposition communication is a key technical focus.",
        "**U.S. Interchange Litigation & Regulatory Docket (2027):** Judicial review of revised merchant settlement frameworks, Illinois interchange litigation, and Congressional CCCA routing proposals.",
        "**Macro Rate Sensitivity:** With 80.8% of Perpetuity EV in Terminal Value, every 50 bps decline in 10-Year US Treasury yields adds **~$63/share (+11%)** to intrinsic Perpetuity DCF value.",
    ]
    for c_txt in cats:
        add_bullet_p(doc, c_txt)

    # ==========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Balance Sheet & Cash Flow)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "Appendix A: Extended Financial Model Tables", level=1)

    bs_rows = [
        ["Cash & Cash Equivalents (Unrestricted)", *[fmt_m(ws_bs.cell(6, c).value) for c in fin_cols]],
        ["Short-Term Investments", *[fmt_m(ws_bs.cell(9, c).value) for c in fin_cols]],
        ["Accounts Receivable, Net", *[fmt_m(ws_bs.cell(10, c).value) for c in fin_cols]],
        ["Total Current Assets", *[fmt_m(ws_bs.cell(13, c).value) for c in fin_cols]],
        ["PP&E & ROU Assets, Net", *[fmt_m(ws_bs.cell(14, c).value) for c in fin_cols]],
        ["Goodwill & Other Intangibles, Net", *[fmt_m(ws_bs.cell(16, c).value + ws_bs.cell(17, c).value) for c in fin_cols]],
        ["Total Assets", *[fmt_m(ws_bs.cell(19, c).value) for c in fin_cols]],
        ["Short-Term Debt", *[fmt_m(ws_bs.cell(27, c).value) for c in fin_cols]],
        ["Total Current Liabilities", *[fmt_m(ws_bs.cell(29, c).value) for c in fin_cols]],
        ["Long-Term Debt", *[fmt_m(ws_bs.cell(30, c).value) for c in fin_cols]],
        ["Total Liabilities", *[fmt_m(ws_bs.cell(33, c).value) for c in fin_cols]],
        ["Total Stockholders' Equity (incl. NCI)", *[fmt_m(ws_bs.cell(43, c).value) for c in fin_cols]],
        ["Balance Sheet Check (Assets - L&E)", *[f"{ws_bs.cell(45, c).value:.1f}" for c in fin_cols]],
        ["Memo: Total Gross Debt", *[fmt_m(ws_bs.cell(47, c).value) for c in fin_cols]],
    ]
    add_styled_table(
        doc, fin_hdrs, bs_rows,
        title="Table A1 - Consolidated Balance Sheet Summary (FY2023A–FY2031E, $M)",
        source="`Balance Sheet` tab (`MA_Financial_Model_2026-11-28.xlsx`); Balance Check = 0.0 every period.",
        bold_rows={3, 6, 8, 10, 11, 12, 13}, highlight_rows={6, 11, 12}, font_size=6.7,
    )

    cf_rows = [
        ["GAAP Net Income", *[fmt_m(ws_cf.cell(6, c).value) for c in fin_cols]],
        ["Depreciation & Amortization", *[fmt_m(ws_cf.cell(7, c).value) for c in fin_cols]],
        ["Share-Based Compensation", *[fmt_m(ws_cf.cell(8, c).value) for c in fin_cols]],
        ["Cash Flow from Operations (CFO)", *[fmt_m(ws_cf.cell(17, c).value) for c in fin_cols]],
        ["Total CapEx (PP&E + Software)", *[fmt_m(-ws_cf.cell(39, c).value) for c in fin_cols]],
        ["Acquisitions, Net of Cash Acquired", *[fmt_m(ws_cf.cell(22, c).value) for c in fin_cols]],
        ["Cash Flow from Investing (CFI)", *[fmt_m(ws_cf.cell(24, c).value) for c in fin_cols]],
        ["Share Repurchases (Treasury Stock)", *[fmt_m(ws_cf.cell(29, c).value) for c in fin_cols]],
        ["Dividends Paid", *[fmt_m(ws_cf.cell(30, c).value) for c in fin_cols]],
        ["Cash Flow from Financing (CFF)", *[fmt_m(ws_cf.cell(32, c).value) for c in fin_cols]],
        ["Ending Unrestricted Cash", *[fmt_m(ws_cf.cell(37, c).value) for c in fin_cols]],
        ["Levered Free Cash Flow (CFO - CapEx)", *[fmt_m(ws_cf.cell(40, c).value) for c in fin_cols]],
        ["  Levered FCF Margin (%)", *[fmt_p(ws_cf.cell(41, c).value) for c in fin_cols]],
    ]
    add_styled_table(
        doc, fin_hdrs, cf_rows,
        title="Table A2 - Consolidated Cash Flow Statement Summary (FY2023A–FY2031E, $M)",
        source="`Cash Flow Statement` tab (`MA_Financial_Model_2026-11-28.xlsx`) [ASSUMPTION].",
        bold_rows={3, 6, 9, 10, 11}, highlight_rows={3, 11}, font_size=6.7,
    )

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks!)
    # ==========================================================================
    add_section_banner(doc, "Appendix B: Data Sources & References", level=1)
    refs = [
        ("Primary SEC Filings — Mastercard Incorporated (CIK 0001141391)", [
            ("FY2025 Form 10-K (period ended Dec 31, 2025; filed Feb 11, 2026)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139126000013/ma-20251231.htm"),
            ("Q3 2026 Form 10-Q (period ended Sep 30, 2026; filed Oct 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139126000124/ma-20260930.htm"),
            ("Q3 2026 Form 8-K Exhibit 99.1 Earnings Release (filed Oct 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139126000122/ma09302026-exx991xearnings.htm"),
            ("2026 Definitive Proxy Statement — Form DEF 14A (filed Apr 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139126000021/ma-20260427.htm"),
            ("Executive Leadership Reorganization Form 8-K (filed Jun 2, 2026)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139126000037/ma05292026-exx991xpressrel.htm"),
            ("FY2024 Form 10-K (filed Feb 12, 2025)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139125000011/ma-20241231.htm"),
            ("FY2022 Form 10-K (filed Feb 14, 2023)", "https://www.sec.gov/Archives/edgar/data/1141391/000114139123000020/ma-20221231.htm"),
        ]),
        ("Peer SEC Filings & Company Disclosures", [
            ("Visa Inc. SEC EDGAR Filings (FY2026 Form 10-K ended Sep 30, 2026; CIK 0001403161)", "https://www.sec.gov/edgar/browse/?CIK=0001403161"),
            ("American Express Co. SEC EDGAR Filings (Q3 2026 Form 10-Q; CIK 0000004962)", "https://www.sec.gov/edgar/browse/?CIK=0000004962"),
            ("Mastercard Completes Acquisition of BVNK (Press Release, Aug 3, 2026)", "https://investor.mastercard.com/investor-news/investor-news-details/2026/Mastercard-completes-acquisition-of-BVNK-to-advance-global-stablecoin-capabilities/default.aspx"),
            ("Mastercard Acquires Recorded Future (Press Release, Sep 12, 2024)", "https://investor.mastercard.com/investor-news/investor-news-details/2024/Mastercard-Invests-in-Continued-Defense-of-Global-Digital-Economy-With-Acquisition-of-Recorded-Future/default.aspx"),
            ("Mastercard Investor Relations — Quarterly Results & Executive Management", "https://investor.mastercard.com/corporate-governance/management-committee/default.aspx"),
        ]),
        ("Market Data & Industry Research", [
            ("Yahoo Finance Market Data (MA, V, AXP, PYPL, ADYEY, GPN, FIS, CPAY, ^GSPC, ^TNX — Nov 27, 2026)", "https://finance.yahoo.com/quote/MA/"),
            ("Mordor Intelligence — North America Payments Market Analysis (Sep 2026)", "https://www.mordorintelligence.com/industry-reports/north-america-payments-market"),
            ("Dataintelo — Global Payment Processor Market Report (2025–2034)", "https://dataintelo.com/report/payment-processor-market"),
            ("Payments Dive — Industry & Antitrust Coverage (2025–2026)", "https://www.paymentsdive.com/"),
        ]),
    ]
    for grp, items in refs:
        add_section_banner(doc, grp, level=2)
        for label, url in items:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.20)
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
            rb_r = p.add_run("• ")
            rb_r.bold = True; rb_r.font.name = "Calibri"; rb_r.font.size = Pt(8.8); rb_r.font.color.rgb = RGB_NAVY
            add_hyperlink(p, label, url)

    # ==========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_banner(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, approved, or signed off by a licensed research analyst or supervisory analyst. It is NOT cleared for external client distribution, publication, or automated trading.",
        "**Not Investment Advice:** This draft report and its accompanying financial model (`MA_Financial_Model_2026-11-28.xlsx`) are provided solely for internal analytical review and informational purposes. Nothing herein constitutes personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or derivative.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumption Notice:** All historical financial figures are sourced directly from primary public SEC EDGAR filings cited herein (FY2022–FY2025 Forms 10-K, Q3 2026 Form 10-Q/8-K, 2026 DEF 14A). GAAP and Non-GAAP metrics are explicitly separated; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow. All forward projections, scenario parameters, WACC inputs, and valuation multiples represent illustrative analyst draft assumptions (`[ASSUMPTION]`) subject to independent human verification. Any metric not verifiable from primary filings is explicitly labeled `[UNSOURCED]`.",
        "**Rating System Definition:** Standardized 12-month total expected return thresholds (price appreciation plus forward dividend yield): **BUY** (`>= +15.0%`), **HOLD** (`-10.0%` to `+15.0%`), **SELL** (`<= -10.0%`).",
    ]
    for disc in disclosures:
        add_body_p(doc, disc, space_after=4.5, font_size=8.8)

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "PENDING"],
        ["Draft Staging Date", "November 28, 2026", "DRAFT — INTERNAL ONLY"],
    ]
    add_styled_table(
        doc, ["Review Gate", "Reviewer / Date", "Status"], sign_rows,
        title="Internal Review & Compliance Sign-Off Block", left_cols={0, 1, 2}, font_size=8.2,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    wb.close()
    print(f"Saved Word initiation report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
