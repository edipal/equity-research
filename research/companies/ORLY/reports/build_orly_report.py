#!/usr/bin/env python3
"""
Task 5 — Programmatic Initiation Report Assembler for O'Reilly Automotive, Inc. (NASDAQ: ORLY)
Produces: research/companies/ORLY/reports/ORLY_Initiation_Report_2026-11-28.docx

Reads:
- Task 1 prose verbatim from ORLY_Research_Document_2026-11-28.md (cleanly parsed into native DOCX styles, zero raw markdown)
- Task 2 & 3 audited numbers directly from ORLY_Financial_Model_2026-11-28.xlsx (data_only=True)
- Task 3 valuation narrative from ORLY_Valuation_Analysis_2026-11-28.md
- Task 4 300 DPI PNG charts from reports/charts/ (all sized <= 5.9" width)
"""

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

BASE = Path("research/companies/ORLY")
MODEL_PATH = BASE / "models/ORLY_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE / "reports/ORLY_Research_Document_2026-11-28.md"
TASK3_PATH = BASE / "reports/ORLY_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/ORLY_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
GRAY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x38, 0x76, 0x1D)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text, font_size=9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* and `code` inline tokens cleanly so ZERO raw markdown remains."""
    # Remove any backticks cleanly
    text = text.replace("`", "")
    # Split on **...** first
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = paragraph.add_run(sp[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = base_color
                else:
                    r = paragraph.add_run(sp)
                    r.font.name = "Calibri"
                    r.font.size = Pt(font_size)
                    r.font.color.rgb = base_color


def add_sec_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.style = "Heading 1"
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        p.style = "Heading 2"
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_body_p(doc, text, space_after=4, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text, symbol="■ ", font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.color.rgb = NAVY_RGB
    r0.bold = True
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, img_name, caption, source, width_in=5.85):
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
    p_img.add_run().add_picture(str(CHARTS_DIR / img_name), width=Inches(min(width_in, 5.95)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(8)
    rs.font.italic = True
    rs.font.color.rgb = GRAY_RGB


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, right_align_from=1, font_size=8.2, title=None, source=None, compact=False):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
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
    pad_hdr = 28 if compact else 45
    pad_row = 18 if compact else 32
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_hdr, bottom=pad_hdr, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        clean_h = str(h).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (GRAY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_row, bottom=pad_row, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.8)
        rs.font.italic = True
        rs.font.color.rgb = GRAY_RGB
    return tbl


def render_md_section(doc, md_text, chart_hooks=None):
    """Convert clean markdown paragraphs, bullets, subheadings, and tables to native DOCX elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line.startswith("---"):
            i += 1
            continue
        if line.startswith("### "):
            heading_txt = line[4:].strip()
            add_sec_heading(doc, heading_txt, level=2)
            if heading_txt in chart_hooks:
                for ch in chart_hooks[heading_txt]:
                    add_chart(doc, *ch)
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl = [len(t_rows) - 1] if t_rows and ("Total" in t_rows[-1][0] or "Blended" in t_rows[-1][0] or "O'Reilly" in t_rows[-1][0]) else []
            add_styled_table(doc, hdrs, t_rows, highlight_rows=hl, font_size=8.0)
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            clean_b = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet_p(doc, clean_b, symbol="• ", font_size=9.3)
            i += 1
            continue
        # Regular paragraph (skip italic source line right after table if redundant)
        if line.startswith("*Source:") and line.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*"))
            r.font.name = "Calibri"
            r.font.size = Pt(8)
            r.font.italic = True
            r.font.color.rgb = GRAY_RGB
        else:
            add_body_p(doc, line, space_after=4, font_size=9.4)
        i += 1


def extract_md_sections(md_path):
    raw = md_path.read_text(encoding="utf-8")
    sections = {}
    parts = re.split(r"\n##\s+", raw)
    for part in parts[1:]:
        nl = part.find("\n")
        title = part[:nl].strip()
        body = part[nl + 1:].strip()
        sections[title] = body
    return sections


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_vs = wb["Valuation Summary"]

    def v(ws, r, c):
        return ws.cell(r, c).value

    cur_px = float(v(ws_wacc, 6, 2))
    dil_sh = float(v(ws_wacc, 11, 2))
    mcap_b = float(v(ws_wacc, 26, 2)) / 1000.0
    ev_b = (float(v(ws_wacc, 26, 2)) + float(v(ws_bs, 44, 7))) / 1000.0
    target_px = float(v(ws_vs, 12, 3))
    target_ret = float(v(ws_vs, 12, 7)) * 100.0
    rating = str(v(ws_vs, 12, 5))
    wacc_val = float(v(ws_wacc, 34, 2)) * 100.0
    tg_val = float(v(ws_dcf, 26, 2)) * 100.0
    em_val = float(v(ws_dcf, 26, 3))
    dcf_perp_px = float(v(ws_dcf, 40, 2))
    dcf_exit_px = float(v(ws_dcf, 40, 3))
    prob_ev = float(v(ws_vs, 19, 5))

    doc = Document()

    # Page setup: Letter, 0.70" margins -> 7.10" usable width (charts capped <= 5.95" per spec!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("O'Reilly Automotive, Inc. (NASDAQ: ORLY)  |  Initiating Coverage  |  November 28, 2026")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8)
        rh.font.color.rgb = GRAY_RGB

        # Running Footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(8)
        rf1.font.color.rgb = GRAY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8)
        r_pg.font.color.rgb = GRAY_RGB
        add_field(r_pg, "PAGE")
        rf2 = ftr.add_run(" of ")
        rf2.font.name = "Calibri"
        rf2.font.size = Pt(8)
        rf2.font.color.rgb = GRAY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8)
        r_num.font.color.rgb = GRAY_RGB
        add_field(r_num, "NUMPAGES")

        # First Page Footer
        fftr = sec.first_page_footer.paragraphs[0]
        fftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        frf = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        frf.font.name = "Calibri"
        frf.font.size = Pt(8)
        frf.font.bold = True
        frf.font.color.rgb = RED_RGB

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_b1 = banner_tbl.cell(0, 0)
    set_cell_shading(c_b1, "8B0000")
    set_cell_margins(c_b1, top=35, bottom=35, left=80, right=80)
    pb1 = c_b1.paragraphs[0]
    pb1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb1.paragraph_format.space_after = Pt(0)
    rb1 = pb1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb1.font.name = "Calibri"
    rb1.font.size = Pt(8.5)
    rb1.font.bold = True
    rb1.font.color.rgb = WHITE_RGB

    c_b2 = banner_tbl.cell(1, 0)
    set_cell_shading(c_b2, NAVY_HEX)
    set_cell_margins(c_b2, top=60, bottom=60, left=100, right=100)
    pb2 = c_b2.paragraphs[0]
    pb2.paragraph_format.space_after = Pt(2)
    rb2 = pb2.add_run("INITIATING COVERAGE  |  O'REILLY AUTOMOTIVE, INC. (NASDAQ: ORLY)")
    rb2.font.name = "Calibri"
    rb2.font.size = Pt(14)
    rb2.font.bold = True
    rb2.font.color.rgb = WHITE_RGB
    pb2b = c_b2.add_paragraph()
    pb2b.paragraph_format.space_before = Pt(0)
    pb2b.paragraph_format.space_after = Pt(0)
    rb2b = pb2b.add_run("North American Automotive Aftermarket  |  Consumer Discretionary  |  November 28, 2026")
    rb2b.font.name = "Calibri"
    rb2b.font.size = Pt(9)
    rb2b.font.italic = True
    rb2b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(2)
    p_sp.paragraph_format.space_after = Pt(2)

    # Top 2-column grid: Left = Rating Box + Analyst Block (2.40"), Right = Figure 1 Stock Chart (4.70")
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c = top_tbl.cell(0, 0)
    right_c = top_tbl.cell(0, 1)
    left_c.width = Inches(2.40)
    right_c.width = Inches(4.70)
    set_cell_shading(left_c, GRAY_HEX)
    set_cell_margins(left_c, top=40, bottom=40, left=65, right=55)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=10)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    rl1 = lp.add_run(f"RATING:  {rating}")
    rl1.font.name = "Calibri"
    rl1.font.size = Pt(12)
    rl1.font.bold = True
    rl1.font.color.rgb = NAVY_RGB

    kv_items = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Price Target:", f"${target_px:.2f} ({target_ret:+.1f}%)"),
        ("52-Week Range:", "$82.73 – $101.70"),
        ("Market Cap (Diluted):", f"${mcap_b:.1f}B"),
        ("Enterprise Value:", f"${ev_b:.1f}B (ex-Leases)"),
        ("Diluted Shares (TSM):", f"{dil_sh:.1f}M"),
        ("Dividend Yield:", "0.0% (100% Buybacks)"),
        ("Credit Rating:", "BBB / Baa1 (Stable)"),
        ("Bear / Base / Bull:", "$68 / $89 / $114"),
    ]
    for k, val_s in kv_items:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.0)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.bold = True
        rk.font.color.rgb = DARK_RGB
        rv = p.add_run(val_s)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.font.color.rgb = NAVY_RGB if "Target" in k else DARK_RGB

    pa = left_c.add_paragraph()
    pa.paragraph_format.space_before = Pt(3)
    pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nDate: November 28, 2026 | DRAFT")
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.2)
    ra.font.italic = True
    ra.font.color.rgb = GRAY_RGB

    rp = right_c.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))
    rps = right_c.add_paragraph()
    rps.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rps.paragraph_format.space_before = Pt(0)
    rps.paragraph_format.space_after = Pt(0)
    rrs = rps.add_run("Figure 1: ORLY 24M Price & Relative Performance vs. S&P 500 & AZO (yfinance, 2026-11-27).")
    rrs.font.name = "Calibri"
    rrs.font.size = Pt(7.2)
    rrs.font.italic = True
    rrs.font.color.rgb = GRAY_RGB

    # Section bar on Page 1
    bar_p = doc.add_paragraph()
    bar_p.paragraph_format.space_before = Pt(4)
    bar_p.paragraph_format.space_after = Pt(3)
    pPr = bar_p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LTBLUE_HEX}"/>'))
    rbar = bar_p.add_run("  INITIATING COVERAGE — HOLD  |  UNMATCHED AUTO PARTS COMPOUNDER; FULL VALUATION WARRANTS PATIENCE")
    rbar.font.name = "Calibri"
    rbar.font.size = Pt(9.4)
    rbar.font.bold = True
    rbar.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets (tight spacing so Page 1 fits cleanly on 1 page)
    p1_bullets = [
        "**Initiating at HOLD with $89.00 12M Target Price (-7.6%).** O'Reilly Automotive is the premier operator in the North American automotive aftermarket, yet at **$96.28** (**26.6x FY2027E P/E** and **18.1x FY2027E EV/EBITDA** vs. AutoZone at 17.7x / 14.7x and Home Depot at 23.0x / 16.4x), shares already price in near-flawless execution under a 4.94% 10Y Treasury yield (`WACC = 8.06%`). Our 50/50 DCF & Comps valuation yields **$88.57** (rounded **$89.00**; probability-weighted **$89.80**), supporting a disciplined **HOLD** rating with an attractive entry zone near **$80–$85**.",
        "**Professional (DIFM) Crosses 50% of Revenue Amid Accelerating Share Gains.** Q3 2026 comps surged **+7.2%** (12.8% two-year stack; +7.1% 9M26), propelled by **>10% Professional comps** for five straight quarters (+13.2% YoY in 9M26) and mid-single-digit DIY growth (+5.9%). Professional crossed **50.1% of LTM revenue** ($9.51B of $18.99B), insulating O'Reilly from e-commerce as commercial shops prioritize 30-minute hot-shot availability over unit price.",
        "**Irreplaceable Hub-and-Spoke & 122% Supplier-Financing Moat Funds Accelerated Growth.** Across **6,758 stores**, **32 DCs** (156,000+ SKUs), and **399 Hubs** (63,000–115,000 SKUs), >95% of stores receive multiple same-day deliveries. Meanwhile, 360-day investment-grade (BBB/Baa1) supplier finance programs ($5.1B confirmed) keep **Accounts Payable at 121.8% of Inventory**, self-funding working capital and enabling **$3.67B** of YTD 2026 buybacks ($31.0B since 2011) alongside a step-up to **265–275** net new stores in FY2027E.",
        "**Key Risks Center on Multiple De-Rating, Cost Inflation & Long-Term BEV Adoption.** Comp normalization from +7% toward FY2024's +2.9% could trigger 4x–6x P/E compression (-$15 to -$22/sh), while elevated delivery-fleet casualty costs, tariff volatility (Q3 included a one-time $39M / 76 bps tariff refund), higher refinancing coupons (4.80%–5.55% notes issued in 2026), and multi-decade BEV fleet penetration constrain multiple expansion.",
    ]
    for b in p1_bullets:
        bp = add_bullet_p(doc, b, symbol="■ ", font_size=8.1)
        bp.paragraph_format.space_before = Pt(0.5)
        bp.paragraph_format.space_after = Pt(2.0)
        bp.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A, FY24A, FY25A, FY26E, FY27E)
    p1_cols = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Key Metric ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [f"${v(ws_is, 5, c):,.0f}" for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [f"{v(ws_is, 6, c)*100:.1f}%" for c in p1_cols],
        ["Comparable Store Sales (%)"] + [f"{v(ws_rev, 26, c)*100:.1f}%" for c in p1_cols],
        ["Gross Margin (%)"] + [f"{v(ws_is, 9, c)*100:.1f}%" for c in p1_cols],
        ["Operating Income — EBIT ($M)"] + [f"${v(ws_is, 12, c):,.0f}" for c in p1_cols],
        ["Operating Margin (%)"] + [f"{v(ws_is, 13, c)*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [f"${v(ws_is, 24, c):,.0f}" for c in p1_cols],
        ["GAAP Diluted EPS (Split-Adj., $)"] + [f"${v(ws_is, 30, c):.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [f"${v(ws_cf, 26, c):,.0f}" for c in p1_cols],
        ["P/E (at $96.28 Current Price)"] + [f"{cur_px / v(ws_is, 30, c):.1f}x" for c in p1_cols],
        ["EV / EBITDA (at $85.1B Current EV)"] + [f"{(ev_b*1000) / v(ws_is, 24, c):.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90],
        bold_rows=[0, 4, 7, 9, 10],
        highlight_rows=[7],
        font_size=7.4,
        compact=True,
        source="O'Reilly FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft Base Case model [ASSUMPTION]. Split-adjusted (15-for-1 June 2025). Basis: US GAAP."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Update fields in Word or LibreOffice if viewing live pagination. Report structure overview below:", font_size=8.5)
    toc_outline = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating Box, Figure 1 Stock Chart, Thesis Bullets, Summary Financials"),
        ("Section 1", "Investment Thesis & Comprehensive Risk Framework (5 Pillars & 11 Categorized Risks)"),
        ("Section 2", "Company 101 — Business Overview, History, Management & Governance, Products, Customers & GTM"),
        ("Section 3", "Industry Overview, Competitive Landscape & North American TAM / SAM Opportunity"),
        ("Section 4", "Financial Analysis, 5-Year Projection Assumptions & Bear / Base / Bull Scenario Analysis"),
        ("Section 5", "Multi-Methodology Valuation Analysis (WACC, DCF, 5×5 Sensitivities, Comps, Football Field)"),
        ("Appendix A", "Extended Financial Model Tables & Automated QA Audit Verification Summary"),
        ("Appendix B", "Data Sources & References (Dated Clickable Primary Filings & Market Sources)"),
        ("Appendix C", "Disclosures, Important Disclaimers & Analyst Review Sign-Off (MANDATORY)"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], toc_outline, col_widths=[1.4, 5.7], right_align_from=2, font_size=8.8)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & BALANCED RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "1. INVESTMENT THESIS & RISK FRAMEWORK", level=1)
    add_body_p(doc,
        "O'Reilly Automotive, Inc. (NASDAQ: ORLY) represents one of the highest-return compounders in U.S. public equities, having delivered **33 consecutive years** of positive comparable store sales, record revenue, and record operating income since its 1993 IPO (FY2025 Form 10-K). Its competitive moat combines physical parts-availability speed across **6,758 stores, 32 distribution centers, and 399 Hub stores** with a structural financial advantage—**121.8% Accounts Payable-to-Inventory coverage** funded via $5.1 billion of investment-grade supplier finance programs—that converts slow-turning hard-parts inventory into a negative working capital cash generator. Despite extraordinary operational momentum in FY2026 (**+7.2% Q3 comps**, **>10% Professional comps**, and a **265–275** net new store acceleration target for FY2027E), we initiate coverage at **HOLD** with a **$89.00 12-month price target (-7.6%)** because current valuation (**26.6x FY2027E P/E**, **18.1x FY2027E EV/EBITDA**) leaves minimal margin of safety in a 4.94% 10-year Treasury yield environment.")

    add_sec_heading(doc, "Core Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Professional (DIFM) Mix Inflection Past 50% Drives Secular Moat Widening:** Professional sales grew at a **12.7% CAGR** from FY2021 ($5.37B) to FY2025 ($8.65B) and accelerated **+13.2% YoY** in 9M 2026 ($7.36B), crossing **50.1% of LTM consolidated revenue** ($9.51B; Q3 2026 10-Q Note 11). Commercial repair bays prioritize 30-to-45-minute hot-shot parts delivery and VIN-accurate fill rates over rock-bottom online pricing because an idle bay costs $125–$175/hour. As Advance Auto Parts shrinks its store footprint and independent jobbers face SKU/working-capital strain, O'Reilly is capturing sticky, first-call commercial wallet share.",
        "**Pillar 2 — Unmatched Hub-and-Spoke Distribution & Owned Real Estate Advantage:** O'Reilly's tiered network (32 DCs carrying 156,000+ SKUs, 399 Hubs averaging 63,000 SKUs and up to 115,000 SKUs in Super Hubs) provides >95% of stores with multiple same-day and weekend deliveries. Owning **42.4% of its stores** (2,791 owned out of 6,585 at YE 2025) plus most DCs caps occupancy inflation and underpins industry-leading **19.8% LTM operating margins** (+210 bps above AutoZone and +1,110 bps above peer median).",
        "**Pillar 3 — Negative Working Capital Supplier Financing & Disciplined Buyback Compounding:** Because 360-day vendor payables ($7.51B) exceed inventory ($6.17B) by $1.34B (121.8% AP/Inv), every newly opened store's inventory generates net cash rather than consuming working capital. Management pairs this structural float with disciplined BBB/Baa1 balance-sheet leverage (2.26x Adjusted Debt/EBITDAR vs. <2.50x target) to retire 3%–4% of diluted shares annually ($31.02B cumulative buybacks since 2011; $3.67B YTD 2026), translating ~6% annual revenue growth into ~10.5%–11.0% Base Case EPS compounding.",
        "**Pillar 4 — Multi-Decade North American Store Expansion Runway:** Far from saturated, O'Reilly is stepping up net new store openings from 207 (FY2025) to **225–235** (FY2026E) and **265–275** (FY2027E), anchored by Northeast/Mid-Atlantic white space (supported by the new Stafford, VA DC), Texas fill-in capacity (new 2nd Dallas Metroplex DC), Mexico (**134 stores** vs. AutoZone's >1,000), and Canada (**29 stores** + wholesale jobber platform via Vast-Auto).",
        "**Pillar 5 — Valuation Discipline & Asymmetric Entry Framework (Why HOLD Today):** At $96.28, ORLY trades at a +50% NTM P/E premium to AutoZone (26.6x vs. 17.7x) and +16% premium to Home Depot (23.0x), while our rigorous 5-year Perpetuity DCF (`WACC 8.06%`, `g 3.00%`) implies **$66.14/sh** and Exit Multiple DCF (`18.0x` FY30E EBITDA) implies **$91.61/sh**. Patient institutional investors should monitor pullbacks toward **$80–$85** (~22x–23.5x FY27E P/E) where forward 12–24 month expected returns clear the +15% Buy hurdle.",
    ]
    for pil in pillars:
        add_bullet_p(doc, pil, symbol="■ ")

    add_chart(doc, "chart_14_scenario_comparison.png",
              "Figure 2 — Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value ($89.80)",
              "Internal draft valuation model (Valuation Summary tab) [ASSUMPTION]; Current price $96.28 as of 2026-11-27.")

    # Load Task 1 sections verbatim!
    t1 = extract_md_sections(TASK1_PATH)

    # Risk Assessment from Task 1 directly in Section 1 (or right after Thesis)
    add_sec_heading(doc, "Investment Risks & Disconfirming Evidence", level=2)
    render_md_section(doc, t1["9. RISK ASSESSMENT"])

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 WITH INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. COMPANY 101: BUSINESS OVERVIEW, HISTORY, MANAGEMENT & STRATEGY", level=1)

    add_sec_heading(doc, "2.1 Company Overview", level=2)
    render_md_section(doc, t1["1. COMPANY OVERVIEW"])
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Revenue Mix by Customer Channel: Professional (DIFM) Crossing >50% of Sales (FY21A–FY30E)",
              "O'Reilly FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q Note 11, internal Base Case model [ASSUMPTION].")

    add_sec_heading(doc, "2.2 Company History & Strategic Evolution", level=2)
    render_md_section(doc, t1["2. COMPANY HISTORY"])

    add_sec_heading(doc, "2.3 Management Team & Corporate Governance", level=2)
    render_md_section(doc, t1["3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"])

    add_sec_heading(doc, "2.4 Products & Services", level=2)
    render_md_section(doc, t1["4. PRODUCTS & SERVICES"])

    add_sec_heading(doc, "2.5 Customers, Hub-and-Spoke Distribution & Go-to-Market Strategy", level=2)
    render_md_section(doc, t1["5. CUSTOMERS & GO-TO-MARKET STRATEGY"])
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — North American Store Network Expansion by Geography: U.S./PR, Mexico & Canada (FY21A–FY30E)",
              "O'Reilly FY2021–FY2025 Form 10-K, Q3 2026 Earnings Release (6,758 stores as of 2026-09-30), internal model [ASSUMPTION].")
    add_chart(doc, "chart_11_supplier_financing_moat.png",
              "Figure 5 — Supplier Financing Working Capital Moat: Accounts Payable Consistently >120% of Inventory",
              "O'Reilly Form 10-K / Q3 2026 Form 10-Q Note 6 ($5.1B Supplier Finance), internal model [ASSUMPTION].")

    # =========================================================================
    # SECTION 3: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM (FROM TASK 1)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & MARKET OPPORTUNITY", level=1)

    add_sec_heading(doc, "3.1 North American Automotive Aftermarket Industry Overview", level=2)
    render_md_section(doc, t1["6. INDUSTRY OVERVIEW"])

    add_sec_heading(doc, "3.2 Competitive Landscape & Peer Benchmarking", level=2)
    render_md_section(doc, t1["7. COMPETITIVE LANDSCAPE"])
    add_chart(doc, "chart_15_peer_margins_comparison.png",
              "Figure 6 — Peer Profitability Benchmark: Gross Margin vs. Operating Margin (ORLY #1 at 19.8% EBIT Margin)",
              "Yahoo Finance (yfinance) LTM metrics as of 2026-11-27 & O'Reilly Q3 2026 Form 10-Q.")

    add_sec_heading(doc, "3.3 Addressable Market Opportunity (TAM / SAM / SOM)", level=2)
    render_md_section(doc, t1["8. MARKET OPPORTUNITY (TAM / SAM / SOM)"])

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2 LIVE TABLES)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. FINANCIAL ANALYSIS, 5-YEAR PROJECTIONS & SCENARIO MODELING", level=1)

    add_sec_heading(doc, "4.1 Historical Financial Performance (FY2021A–LTM Q3 2026A)", level=2)
    add_body_p(doc,
        "Between FY2021 and FY2025, O'Reilly compounded consolidated revenue at a **7.5% CAGR** (from **$13,327.6M** to **$17,782.0M**) and accelerated further to **$18,988.2M** on an LTM Q3 2026 basis (+9.0% YoY in 9M 2026). Growth was powered by two mutually reinforcing engines: uninterrupted U.S. comparable store sales (**+13.3%** FY21, **+6.4%** FY22, **+7.9%** FY23, **+2.9%** FY24, **+4.7%** FY25, and **+7.1%** 9M 2026 including **+7.2%** in Q3 2026) and disciplined net store expansion from 5,784 stores (YE 2021) to **6,758 stores** (Q3 2026). Gross margin held rock-solid in a 51.2%–52.7% band (**51.8%** LTM Q3 2026, boosted +76 bps in Q3 2026 by a $39M tariff refund), while operating income expanded from $2,917.2M (FY21) to **$3,754.3M** LTM Q3 2026 (**19.8%** EBIT margin; **$4,302.8M** GAAP EBITDA at **22.7%** margin). Paired with **$14.9 billion** of share repurchases across FY2021–9M 2026 that shrank split-adjusted diluted shares by **22%** (from 1,044.2M in FY21 to 812.2M in Q3 2026), GAAP diluted EPS compounded from **$2.07** (FY21) to **$3.28** LTM Q3 2026 (+10.9% annualized).")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 7 — Consolidated Revenue Trajectory ($B) & YoY Growth Rate (FY21A–FY30E)",
              "O'Reilly FY2021–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal Base Case model [ASSUMPTION].")
    add_chart(doc, "chart_05_comp_store_sales_history.png",
              "Figure 8 — U.S. Comparable Store Sales Growth History & Forecast (FY21A–FY30E)",
              "O'Reilly Form 10-K / Q3 2026 PR, internal Base Case model [ASSUMPTION].")

    # Table: Full Income Statement (FY22A..FY30E — 9 compact columns!)
    is_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY22A..LTM..FY30E (10 cols)
    is_hdrs = ["Income Statement ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    is_rows = [
        ["Total Revenue"] + [f"{v(ws_is, 5, c):,.0f}" for c in is_cols],
        ["  YoY Growth (%)"] + [f"{v(ws_is, 6, c)*100:.1f}%" for c in is_cols],
        ["Cost of Goods Sold"] + [f"{v(ws_is, 7, c):,.0f}" for c in is_cols],
        ["Gross Profit"] + [f"{v(ws_is, 8, c):,.0f}" for c in is_cols],
        ["  Gross Margin (%)"] + [f"{v(ws_is, 9, c)*100:.1f}%" for c in is_cols],
        ["SG&A Expenses"] + [f"{v(ws_is, 10, c):,.0f}" for c in is_cols],
        ["  SG&A (% of Sales)"] + [f"{v(ws_is, 11, c)*100:.1f}%" for c in is_cols],
        ["Operating Income (EBIT)"] + [f"{v(ws_is, 12, c):,.0f}" for c in is_cols],
        ["  EBIT Margin (%)"] + [f"{v(ws_is, 13, c)*100:.1f}%" for c in is_cols],
        ["Interest & Other, Net"] + [f"{v(ws_is, 16, c):,.0f}" for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [f"{v(ws_is, 17, c):,.0f}" for c in is_cols],
        ["Income Tax Provision"] + [f"{v(ws_is, 18, c):,.0f}" for c in is_cols],
        ["GAAP Net Income"] + [f"{v(ws_is, 20, c):,.0f}" for c in is_cols],
        ["GAAP EBITDA (Memo)"] + [f"{v(ws_is, 24, c):,.0f}" for c in is_cols],
        ["  EBITDA Margin (%)"] + [f"{v(ws_is, 25, c)*100:.1f}%" for c in is_cols],
        ["Diluted Shares (M)"] + [f"{v(ws_is, 29, c):,.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${v(ws_is, 30, c):.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[1.60] + [0.55]*10,
        bold_rows=[0, 3, 7, 12, 13, 16],
        highlight_rows=[7, 12, 16],
        font_size=7.0,
        title="Table 1 — Consolidated Income Statement (FY2022A–FY2030E, Base Case, US GAAP)",
        source="O'Reilly FY2022–FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Income Statement tab) [ASSUMPTION]."
    )

    add_sec_heading(doc, "4.2 5-Year Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_body_p(doc,
        "Our Base Case 5-year projections anchor FY2026E directly on management's raised October 28, 2026 guidance ($19.0B–$19.3B revenue, 5.5%–6.5% comps, 51.6%–52.1% gross margin, 19.5%–20.0% EBIT margin, $3.25–$3.35 EPS, $1.3B–$1.4B CapEx, $1.9B–$2.2B FCF, 225–235 net new stores) and model a gradual, realistic normalization across FY2027E–FY2030E:")
    assump_bullets = [
        "**Channel & Store Revenue Drivers [ASSUMPTION]:** We model FY2026E revenue of **$19,239.6M (+8.2% YoY; ~6.2% implied comps)**—comprised of +5.2% DIY ($9.22B) and +12.0% Professional ($9.69B)—followed by **6.3%** growth in FY2027E ($20,461.8M, matching consensus $20.48B), tapering smoothly to **5.1%** by FY2030E ($23,997.6M; **6.2% 5Y CAGR**). Professional grows at an **8.9% 5Y CAGR** vs. **3.4%** for DIY, lifting Professional mix to **55.6%** by FY2030E. Net store openings step up from **230** (FY26E) to **270** (FY27E, midpoint of management's 265–275 target) and **285** (FY30E), expanding total stores to **7,925** (7,500 U.S./PR, 315 Mexico, 110 Canada).",
        "**Gross Margin & SG&A Operating Leverage [ASSUMPTION]:** Gross margin is modeled at **51.9%** in FY2026E (including Q3's $39M tariff refund), dipping slightly to **51.8%** in FY2027E as the refund laps before expanding +10–20 bps annually via private-label mix and DC scale to **52.2%** by FY2030E. SG&A improves modestly from **32.0%** (FY26E) to **31.5%** (FY30E) as commercial store density offsets ~3%–3.5% wage inflation, expanding EBIT margin from **19.9%** (FY26E) to **20.7%** (FY30E; GAAP EBITDA margin **23.8%**).",
        "**CapEx, Supplier-Financed Working Capital & Capital Allocation [ASSUMPTION]:** Growth CapEx peaks at **7.0% of sales** ($1,347M) in FY2026E and **6.6%** ($1,351M) in FY2027E (reflecting 270 store builds + Dallas/Mid-Atlantic DCs), moderating to **5.2%** ($1,248M) by FY2030E. Working capital preserves O'Reilly's **~122% AP-to-inventory ratio** (DPO 291–295 days vs. DIO 238–242 days; CCC ~-45 days), generating ~$78M–$116M/yr of working capital cash inflows. Excess FCF ($2.06B in FY26E rising to **$3.13B** by FY30E) plus $500M/yr of incremental IG debt (keeping Adjusted Debt/EBITDAR safely at ~2.1x–2.3x) funds **$2.75B–$3.55B/yr** in share repurchases in FY27E–FY30E (after $3.85B in FY26E), driving diluted EPS from **$3.32** (FY26E) to **$4.89** (FY30E; **10.5% 5Y CAGR**).",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab, symbol="• ")

    add_chart(doc, "chart_06_store_openings_and_productivity.png",
              "Figure 9 — Net New Store Expansion Acceleration & Sales per Average Store (FY21A–FY30E)",
              "O'Reilly Form 10-K, Q3 2026 Earnings Call, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_07_gross_margin_trajectory.png",
              "Figure 10 — Gross Profit ($B) & Gross Margin Stability Near ~52% (FY21A–FY30E)",
              "O'Reilly Form 10-K / Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_08_ebit_and_ebitda_margins.png",
              "Figure 11 — Operating Margin (EBIT) & GAAP EBITDA Margin Progression (FY21A–FY30E)",
              "O'Reilly Form 10-K / Q3 2026 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_09_diluted_eps_and_buybacks.png",
              "Figure 12 — Split-Adjusted Diluted EPS Compounding & Share Count Shrink (FY21A–FY30E)",
              "O'Reilly Form 10-K (15-for-1 split-adjusted), Income Statement tab [ASSUMPTION].")

    add_sec_heading(doc, "4.3 Cash Flow, Balance Sheet & Credit Profile", level=2)
    add_body_p(doc,
        "O'Reilly's cash conversion is exceptional despite elevated store-opening and DC CapEx. Levered Free Cash Flow rebounds from $1,593.2M in FY2025 (temporarily depressed by $1.07B cash tax payments and $605M inventory build) to **$2,055.2M** in FY2026E (midpoint of $1.9B–$2.2B guidance) and expands at a **14.5% CAGR** to **$3,131.6M** by FY2030E (13.0% FCF margin; 92% net income conversion). On the Balance Sheet, shareholders' equity remains intentionally negative (**$(2,092.6)M** at Q3 2026) purely due to $31.02B of cumulative share repurchases retired directly against retained earnings—a hallmark of high-ROIC capital return rather than financial distress. Debt maturities are well laddered through 2037 ($7,750M principal; 4.53% weighted-average effective rate; $2.25B undrawn revolver; S&P BBB / Moody's Baa1 Stable).")

    add_chart(doc, "chart_10_fcf_and_capex_profile.png",
              "Figure 13 — Operating Cash Flow, Growth CapEx & Levered Free Cash Flow (FY21A–FY30E)",
              "O'Reilly Form 10-K / Q3 2026 10-Q, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_cash_conversion_cycle.png",
              "Figure 14 — Working Capital Efficiency: Negative Cash Conversion Cycle (~-45 Days)",
              "O'Reilly Form 10-K / Q3 2026 10-Q, Balance Sheet tab [ASSUMPTION].")
    add_chart(doc, "chart_13_debt_maturity_profile.png",
              "Figure 15 — Senior Notes & Commercial Paper Maturity Ladder (as of September 30, 2026)",
              "O'Reilly Q3 2026 Form 10-Q Note 7 ($7,750M principal; weighted-avg rate 4.53%).")

    # Summary Cash Flow & Balance Sheet Table (FY23A..FY30E)
    cf_cols = [4, 5, 6, 8, 9, 10, 11, 12]
    cf_hdrs = ["Cash Flow & Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [f"{v(ws_cf, 12, c):,.0f}" for c in cf_cols],
        ["Capital Expenditures"] + [f"{v(ws_cf, 15, c):,.0f}" for c in cf_cols],
        ["Levered Free Cash Flow (FCF)"] + [f"{v(ws_cf, 26, c):,.0f}" for c in cf_cols],
        ["Share Repurchases"] + [f"{v(ws_cf, 20, c):,.0f}" for c in cf_cols],
        ["Cash & Equivalents (Ending)"] + [f"{v(ws_bs, 6, c):,.0f}" for c in cf_cols],
        ["Inventory"] + [f"{v(ws_bs, 9, c):,.0f}" for c in cf_cols],
        ["Accounts Payable"] + [f"{v(ws_bs, 20, c):,.0f}" for c in cf_cols],
        ["AP / Inventory Ratio (%)"] + [f"{v(ws_bs, 42, c)*100:.1f}%" for c in cf_cols],
        ["Long-Term Debt (Carrying)"] + [f"{v(ws_bs, 24, c):,.0f}" for c in cf_cols],
        ["Shareholders' Equity / (Deficit)"] + [f"{v(ws_bs, 33, c):,.0f}" for c in cf_cols],
        ["Total Assets"] + [f"{v(ws_bs, 18, c):,.0f}" for c in cf_cols],
        ["Balance Sheet Check (= 0.00)"] + [f"{v(ws_bs, 35, c):.2f}" for c in cf_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.06] + [0.63]*8,
        bold_rows=[0, 2, 7, 8, 10, 11],
        highlight_rows=[2, 7, 11],
        font_size=7.3,
        title="Table 2 — Cash Flow Statement & Balance Sheet Highlights (FY2023A–FY2030E, Base Case)",
        source="O'Reilly Form 10-K, Cash Flow Statement & Balance Sheet tabs [ASSUMPTION]. Balance check verified 0.00 every period."
    )

    add_sec_heading(doc, "4.4 Bear / Base / Bull Scenario Analysis [ASSUMPTION]", level=2)
    sc_rows = [
        ["Bear Case (20% Prob.)", "3.9% CAGR", "50.6%", "18.5%", "200–225/yr", "2.50% / 14.5x", "$68.00 (-29.4%)"],
        ["Base Case (60% Prob.)", "6.2% CAGR", "52.2%", "20.7%", "230–285/yr", "3.00% / 18.0x", "$89.00 (-7.6%)"],
        ["Bull Case (20% Prob.)", "7.5% CAGR", "53.0%", "21.8%", "235–310/yr", "3.50% / 20.5x", "$114.00 (+18.4%)"],
        ["Probability-Weighted", "6.0% CAGR", "52.0%", "20.5%", "~260/yr", "3.00% / 17.8x", "$89.80 (-6.7%)"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "FY25–30E Rev", "FY30E GM", "FY30E EBIT%", "New Stores/Yr", "Term g / Exit", "12M Implied Target"],
        sc_rows,
        col_widths=[1.45, 0.85, 0.72, 0.80, 0.90, 1.05, 1.33],
        bold_rows=[1, 3],
        highlight_rows=[3],
        font_size=7.8,
        title="Table 3 — Bear / Base / Bull Scenario Operating & Valuation Comparison",
        source="Internal draft model (Scenarios & Valuation Summary tabs) [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 5: VALUATION ANALYSIS (TASK 3 + LIVE EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "5. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)
    t3 = extract_md_sections(TASK3_PATH)

    add_sec_heading(doc, "5.1 Executive Valuation Reconciliation & Football Field", level=2)
    render_md_section(doc, t3["1. EXECUTIVE VALUATION SUMMARY & RATING"])
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 16 — Valuation Football Field: Multi-Methodology Reconciliation ($89.00 Target — HOLD)",
              "Internal draft model (Valuation Summary tab) [ASSUMPTION]. Current price $96.28 as of 2026-11-27.")

    add_sec_heading(doc, "5.2 Gross-Capitalization WACC Build (8.06%)", level=2)
    render_md_section(doc, t3["2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD"])

    add_sec_heading(doc, "5.3 Discounted Cash Flow (DCF) Valuation & 5×5 Sensitivities", level=2)
    render_md_section(doc, t3["3. DISCOUNTED CASH FLOW (DCF) ANALYSIS"])
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 — DCF 5×5 Sensitivity Heatmap: Perpetuity Growth Method (WACC vs. Terminal Growth g)",
              "Internal draft DCF model (DCF tab Rows 44–49, live SUMPRODUCT formulas) [ASSUMPTION]. Center cell = $66.14.")
    add_chart(doc, "chart_29_dcf_value_bridge.png",
              "Figure 18 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method = $91.61/share)",
              "Internal draft DCF model (DCF tab Col C, 18.0x FY30E EBITDA, WACC 8.06%) [ASSUMPTION].")

    add_sec_heading(doc, "5.4 Comparable Company Analysis (7 Verified Public Peers)", level=2)
    render_md_section(doc, t3["4. COMPARABLE COMPANY ANALYSIS"])
    add_chart(doc, "chart_16_peer_multiples_scatter.png",
              "Figure 19 — Peer Relative Valuation Regression: Operating Margin (%) vs. EV / NTM EBITDA (x)",
              "Comparable Companies tab (yfinance consensus NTM estimates as of 2026-11-27 & ORLY model).")

    add_sec_heading(doc, "5.5 Scenario Cross-Check, Catalysts & Risks to Target Price", level=2)
    render_md_section(doc, t3["5. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK `[ASSUMPTION]`"])
    render_md_section(doc, t3["6. KEY CATALYSTS & RISKS TO TARGET PRICE"])

    # =========================================================================
    # APPENDICES (A: MODEL QA, B: HYPERLINKED DATA SOURCES, C: MANDATORY DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: EXTENDED MODEL VERIFICATION & QA AUDIT SUMMARY", level=1)
    qa_rows = [
        ["Financial Model Workbook", "ORLY_Financial_Model_2026-11-28.xlsx (9 canonical live-formula tabs)"],
        ["LibreOffice Formula Audit (recalc_xlsx.py)", "PASS (exit 0) — 1,372 live formulas, 0 errors, 0 uncached formulas, 0 What-If data tables"],
        ["DCF Methodology Validator (validate_dcf.py)", "PASS (exit 0) — 0 errors; 1 expected informational diagnostic (TV % of EV = 81.0%, disclosed)"],
        ["Balance Sheet Integrity Check", "0.00 difference across all 11 historical & projected periods (FY2021A–FY2030E)"],
        ["Geographic Revenue Reconciliation", "0.00 difference between Customer Channel Total and Geographic Revenue Estimate every year"],
        ["WACC Capitalization Weight Check", "100.00% (90.96% Equity + 9.04% Gross Debt + 0.00% Preferred; ex-ASC 842 operating leases)"],
        ["Share Split Consistency", "100% retroactively adjusted for June 10, 2025 15-for-1 forward stock split across FY21A–FY30E"],
    ]
    add_styled_table(doc, ["Audit Dimension", "Verified Result"], qa_rows, col_widths=[2.6, 4.5], right_align_from=2, font_size=8.4)

    add_sec_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    add_body_p(doc, "All primary SEC filings, earnings releases, transcripts, and market sources consulted in this initiating coverage draft are listed below with verified dates and clickable links:", font_size=9.0)

    sources_list = [
        ("O'Reilly Automotive, Inc. Form 10-Q (Q3 2026, ended Sept 30, 2026) — filed 2026-11-06", "https://www.sec.gov/Archives/edgar/data/898173/000089817326000053/orly-20260930x10q.htm"),
        ("O'Reilly Automotive, Inc. Form 8-K Ex. 99.1 (Q3 2026 Earnings Release & FY26 Guidance) — filed 2026-10-28", "https://www.sec.gov/Archives/edgar/data/898173/000089817326000050/orly-ex99d1.htm"),
        ("O'Reilly Automotive, Inc. Form 424B5 (Senior Notes Prospectus Supplement) — filed 2026-08-10", "https://www.sec.gov/Archives/edgar/data/898173/000110465926093079/tm2622552-1_424b5.htm"),
        ("O'Reilly Automotive, Inc. Definitive Proxy Statement (DEF 14A) — filed 2026-03-27", "https://www.sec.gov/Archives/edgar/data/898173/000089817326000014/orly-20251231xdef14a.htm"),
        ("O'Reilly Automotive, Inc. Form 10-K (FY2025, ended Dec 31, 2025) — filed 2026-02-27", "https://www.sec.gov/Archives/edgar/data/898173/000089817326000009/orly-20251231x10k.htm"),
        ("O'Reilly Automotive, Inc. Form 10-K (FY2023, ended Dec 31, 2023) — filed 2024-02-28", "https://www.sec.gov/Archives/edgar/data/898173/000089817324000009/orly-20231231x10k.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000898173) — retrieved 2026-11-28", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000898173.json"),
        ("O'Reilly Automotive Q3 2026 Earnings Call Transcript — 2026-10-29", "https://www.fool.com/earnings/call-transcripts/2026/10/29/oreilly-automotive-orly-q3-2026-earnings-call-transcript/"),
        ("O'Reilly Automotive 2026 Analyst Day Transcript — 2026-09-17", "https://d2ghdaxqb194v2.cloudfront.net/3012/201473.pdf"),
        ("AutoZone, Inc. FY2026 Annual Report — filed 2026-10-26", "https://www.sec.gov/Archives/edgar/data/866787/000110465926119183/azo-20260829xars.pdf"),
        ("Advance Auto Parts, Inc. FY2025 Annual Report — 2026", "https://s1.q4cdn.com/172833328/files/doc_financials/2025/ar/2025-Annual-Report.pdf"),
        ("S&P Global Ratings & Moody's Credit Profile Reference (BBB / Baa1 Stable) — 2026-10-08", "https://investmentgrade.com/oreilly-auto-parts-credit-rating-nnn-cap-rate/"),
        ("Global Market Insights — Auto Parts Retail Market Report (2026–2035)", "https://www.gminsights.com/industry-analysis/auto-parts-retail-market"),
    ]
    for title_s, url_s in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.18)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(8.8)
        add_hyperlink(p, title_s, url_s)
    add_bullet_p(doc, "Yahoo Finance (yfinance) Market Pricing, Beta, 10-Year U.S. Treasury (^TNX 4.94%), and Peer Consensus Estimates (ORLY, AZO, GPC, AAP, LKQ, TSCO, HD, LOW) — closing prices as of November 27, 2026.", symbol="• ", font_size=8.8)

    add_sec_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has NOT been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer. It is intended solely for internal workflow evaluation and must not be distributed externally.",
        "**Not Investment Advice / No Solicitation:** Nothing in this draft report or accompanying financial model constitutes personalized investment advice, a fiduciary recommendation, an offer to sell, or a solicitation of an offer to buy any security. Investors should consult qualified financial advisors and conduct independent due diligence before making investment decisions.",
        "**Data Verification & Assumption Methodology:** Historical financial figures are extracted directly from O'Reilly Automotive, Inc.'s primary SEC filings (Form 10-K, Form 10-Q, Form 8-K, DEF 14A) and verified public market feeds cited in Appendix B. All forward financial projections, scenario weights, WACC parameters, and target multiples represent illustrative analyst draft assumptions ([ASSUMPTION]) subject to human review and revision. Any figure that cannot be verified from primary disclosures is explicitly tagged [UNSOURCED]. GAAP and Non-GAAP metrics (such as Adjusted Debt-to-EBITDAR and Free Cash Flow) are explicitly separated and reconciled.",
        "**Rating Scale Definition:** Standardized 12-month expected total return thresholds applied consistently throughout this draft: Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%).",
    ]
    for d in disclaimers:
        add_bullet_p(doc, d, symbol="▪ ", font_size=8.6)

    signoff_rows = [
        ["Lead Research Analyst:", "[ANALYST NAME — REVIEW REQUIRED]", "Status:", "DRAFT — INTERNAL REVIEW ONLY"],
        ["Supervisory Analyst:", "[SUPERVISORY REVIEW — PENDING]", "Draft Date:", "November 28, 2026"],
    ]
    add_styled_table(doc, ["Review Role", "Sign-Off Placeholder", "Field", "Status"], signoff_rows,
                     col_widths=[1.5, 2.3, 1.0, 2.3], right_align_from=4, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved Task 5 Initiation Report DOCX to {OUT_DOCX}")


if __name__ == "__main__":
    main()
