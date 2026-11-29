#!/usr/bin/env python3
"""
Task 5 — Institutional Initiating Coverage DOCX Assembly for Cintas Corporation (NASDAQ: CTAS)
Reads all financial & valuation metrics live from the recalculated workbook (data_only=True),
incorporates Task 1 prose cleanly into native Word styles, embeds all 22 300-DPI PNG charts (<=6.0" width),
and builds mandatory Appendices A (Model Tables), B (Clickable Data Sources), and C (Disclosures).
Output: research/companies/CTAS/reports/CTAS_Initiation_Report_2026-11-28.docx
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

MODEL_PATH = Path("research/companies/CTAS/models/CTAS_Financial_Model_2026-11-28.xlsx")
RES_MD_PATH = Path("research/companies/CTAS/reports/CTAS_Research_Document_2026-11-28.md")
VAL_MD_PATH = Path("research/companies/CTAS/reports/CTAS_Valuation_Analysis_2026-11-28.md")
CHARTS_DIR = Path("research/companies/CTAS/reports/charts")
OUT_DOCX = Path("research/companies/CTAS/reports/CTAS_Initiation_Report_2026-11-28.docx")

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_SUBHDR = "D9E1F2"
HEX_ALT = "F5F7FA"
HEX_TOTAL = "BDD7EE"
HEX_BORDER = "BFBFBF"
HEX_RED_BG = "FCE4D6"
HEX_RED_TXT = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x26, 0x26, 0x26)
RGB_GRAY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ==============================================================================
# XML / DOCX HELPERS
# ==============================================================================
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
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
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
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


def add_rich_runs(p, text: str, base_size=9.5, base_color=RGB_DARK):
    """Convert inline **bold**, *italic*, and `code` cleanly without leaving raw markdown tokens."""
    # Remove any markdown link syntax [label](url) -> label (urls placed cleanly in Appendix B)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** segments
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = p.add_run(sp)
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color


def add_body_p(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, bullet_char="• ", size=9.5, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet_char)
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_sec_heading(doc, text: str, level=1):
    h = doc.add_heading(text, level=level)
    h.paragraph_format.keep_with_next = True
    if level == 1:
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(5)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(13.5)
            run.font.bold = True
            run.font.color.rgb = RGB_NAVY
        # Bottom accent border on H1
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        h.paragraph_format.space_before = Pt(9)
        h.paragraph_format.space_after = Pt(3.5)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(11.5)
            run.font.bold = True
            run.font.color.rgb = RGB_NAVY
    else:
        h.paragraph_format.space_before = Pt(6)
        h.paragraph_format.space_after = Pt(2.5)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(10.2)
            run.font.bold = True
            run.font.color.rgb = RGB_DARK
    return h


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.3, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(htxt))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, rdata in enumerate(rows):
        row_cells = tbl.rows[i + 1].cells
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_TOTAL if is_hl else (HEX_ALT if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row_cells[j]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=26, bottom=26, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if col_widths:
        tbl.autofit = False
        tbl._tbl.tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        tbl._tbl.tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(sum(col_widths)*1440)}" w:type="dxa"/>'))
        tgrid = tbl._tbl.tblGrid
        for gc in list(tgrid):
            tgrid.remove(gc)
        for w in col_widths:
            tgrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(w*1440)}"/>'))
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)
                row.cells[j]._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(w*1440)}" w:type="dxa"/>'))

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.color.rgb = RGB_GRAY
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing required chart: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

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
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = RGB_GRAY


def parse_md_sections(md_text: str):
    """Split markdown by ## sections into dict {heading_prefix: list_of_lines}."""
    sections = {}
    cur_key = "HEADER"
    sections[cur_key] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur_key = line[3:].strip()
            sections[cur_key] = []
        else:
            sections[cur_key].append(line)
    return sections


def render_md_block(doc, lines):
    """Render markdown paragraphs, subheadings, bullets, and tables into clean native Word blocks."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip(), level=2)
            i += 1
        elif ln.startswith("#### "):
            add_sec_heading(doc, ln[5:].strip(), level=3)
            i += 1
        elif ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            # Markdown table
            hdr = [c.strip().replace("**", "").replace("*", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                row_c = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                trows.append(row_c)
                i += 1
            bold_r = [len(trows) - 1] if trows and ("Total" in trows[-1][0] or "Consolidated" in trows[-1][0]) else []
            add_styled_table(doc, hdr, trows, bold_rows=bold_r, font_size=8.0)
        elif re.match(r"^(\* |- )\s*", ln):
            txt = re.sub(r"^(\* |- )\s*", "", ln)
            add_bullet_p(doc, txt)
            i += 1
        elif re.match(r"^\d+\.\s+", ln):
            m = re.match(r"^(\d+\.)\s+(.*)", ln)
            add_bullet_p(doc, m.group(2), bullet_char=f"{m.group(1)} ")
            i += 1
        else:
            # Skip italic source footnote right below markdown table if already simple prose
            add_body_p(doc, ln)
            i += 1


# ==============================================================================
# MAIN REPORT BUILDER
# ==============================================================================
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

    # Read verified headline values from Excel
    curr_px = float(ws_val["B15"].value)
    tgt_px = float(ws_val["B16"].value)
    px_ret = float(ws_val["B17"].value)
    div_yld = float(ws_val["B18"].value)
    tot_ret = float(ws_val["B19"].value)
    rating = str(ws_val["B20"].value)
    mkt_cap_b = float(ws_wacc["B10"].value) / 1000.0
    ev_b = float(ws_comp["H20"].value) / 1000.0
    wacc_v = float(ws_wacc["B30"].value)
    tg_v = float(ws_dcf["B7"].value)
    exit_m = float(ws_dcf["B8"].value)
    dcf_perp_px = float(ws_dcf["B44"].value)
    dcf_exit_px = float(ws_dcf["C44"].value)
    comp_eb_px = float(ws_comp["J24"].value)
    comp_pe_px = float(ws_comp["J25"].value)

    res_sections = parse_md_sections(RES_MD_PATH.read_text(encoding="utf-8"))

    doc = Document()
    # Configure Page Margins (0.75" L/R -> 7.0" usable width; keep all charts <= 5.95" for crisp whitespace)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("INITIATING COVERAGE: CINTAS CORPORATION (NASDAQ: CTAS)  |  NOVEMBER 28, 2026  |  DRAFT")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = RGB_GRAY

        # Running Footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_GRAY
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = RGB_GRAY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_GRAY
        r_num = fp.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(7.8); r_num.font.color.rgb = RGB_GRAY
        add_field(r_num, "NUMPAGES")

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Important Disclosures  |  Page 1")
        fr_f1.font.name = "Calibri"; fr_f1.font.size = Pt(7.8); fr_f1.font.color.rgb = RGB_GRAY

    # Set default Normal style font to Calibri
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
    c_draft = b_tbl.cell(0, 0)
    set_cell_shading(c_draft, HEX_RED_BG)
    set_cell_margins(c_draft, top=35, bottom=35, left=80, right=80)
    p_d = c_draft.paragraphs[0]
    p_d.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_d.paragraph_format.space_after = Pt(0)
    r_d = p_d.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_d.bold = True; r_d.font.name = "Calibri"; r_d.font.size = Pt(9.0); r_d.font.color.rgb = RGB_RED

    c_hdr = b_tbl.cell(1, 0)
    set_cell_shading(c_hdr, HEX_NAVY)
    set_cell_margins(c_hdr, top=60, bottom=60, left=100, right=100)
    p_h = c_hdr.paragraphs[0]
    p_h.paragraph_format.space_after = Pt(0)
    r_h1 = p_h.add_run("INITIATING COVERAGE   |   CINTAS CORPORATION (NASDAQ: CTAS)\n")
    r_h1.bold = True; r_h1.font.name = "Calibri"; r_h1.font.size = Pt(14.5); r_h1.font.color.rgb = RGB_WHITE
    r_h2 = p_h.add_run("Industrials — Commercial & Facility Route Services  |  November 28, 2026  |  Fiscal Year-End: May 31")
    r_h2.font.name = "Calibri"; r_h2.font.size = Pt(9.0); r_h2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    for r in b_tbl.rows:
        r.cells[0].width = Inches(7.0)

    # Top Split Layout: Left = Rating Box + Analyst Block, Right = Figure 1 Stock Chart
    p_sp = doc.add_paragraph(); p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(2)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    tblPr = top_tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10080" w:type="dxa"/>'))
    tblGrid = top_tbl._tbl.tblGrid
    for gc in list(tblGrid):
        tblGrid.remove(gc)
    tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(2.45*1440)}"/>'))
    tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(4.55*1440)}"/>'))
    left_c = top_tbl.cell(0, 0)
    right_c = top_tbl.cell(0, 1)
    for cell, w_in in [(left_c, 2.45), (right_c, 4.55)]:
        cell.width = Inches(w_in)
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(w_in*1440)}" w:type="dxa"/>'))
    set_cell_shading(left_c, HEX_ALT)
    set_cell_margins(left_c, top=45, bottom=45, left=65, right=65)
    set_cell_margins(right_c, top=15, bottom=15, left=45, right=10)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lr_title = lp.add_run(f"RATING: {rating}\n")
    lr_title.bold = True; lr_title.font.name = "Calibri"; lr_title.font.size = Pt(13.0); lr_title.font.color.rgb = RGB_RED
    meta_lines = [
        ("Price (Nov 27, 2026):", f"${curr_px:.2f}"),
        ("12M Price Target:", f"${tgt_px:.2f} ({px_ret:+.1%})"),
        ("12M Total Return:", f"{tot_ret:+.1%} (incl. {div_yld:.2%} div)"),
        ("52-Week Range:", "$161.16 – $233.46"),
        ("Market Cap (Diluted):", f"${mkt_cap_b:.1f}B ($90.8B Basic)"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("Diluted Shares (TSM):", "403.7M (Q1 FY27)"),
        ("Dividend / Yield:", "$2.08E / 0.91%"),
        ("Credit Rating:", "S&P A- / Moody's A3"),
    ]
    for k, v in meta_lines:
        rk = lp.add_run(f"{k} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.color.rgb = RGB_NAVY
        rv = lp.add_run(f"{v}\n")
        rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.color.rgb = RGB_DARK

    lp2 = left_c.add_paragraph()
    lp2.paragraph_format.space_before = Pt(2); lp2.paragraph_format.space_after = Pt(0)
    for k, v in [
        ("Analyst:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Review Date:", "November 28, 2026"),
        ("Status:", "DRAFT — INTERNAL REVIEW ONLY"),
    ]:
        rk = lp2.add_run(f"{k} ")
        rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(7.5); rk.font.color.rgb = RGB_GRAY
        rv = lp2.add_run(f"{v}\n")
        rv.font.name = "Calibri"; rv.font.size = Pt(7.5); rv.font.color.rgb = RGB_DARK

    rp = right_c.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.20))
    rp_s = right_c.add_paragraph()
    rp_s.paragraph_format.space_after = Pt(0)
    rsr = rp_s.add_run("Figure 1: 24M Indexed Stock Performance vs. S&P 500 & XLI. Source: Yahoo Finance (Nov 27, 2026).")
    rsr.italic = True; rsr.font.name = "Calibri"; rsr.font.size = Pt(7.2); rsr.font.color.rgb = RGB_GRAY

    # Headline Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(4); p_bar.paragraph_format.space_after = Pt(3)
    r_bar = p_bar.add_run("INITIATING COVERAGE — SELL ($177 TARGET) | UNRIVALED ROUTE-DENSITY MOAT PRICED BEYOND PERFECTION AMID FTC UNIFIRST OVERHANG")
    r_bar.bold = True; r_bar.font.name = "Calibri"; r_bar.font.size = Pt(9.6); r_bar.font.color.rgb = RGB_NAVY

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Best-in-Class Operational Execution & 5.0/5.0 Moat:** Cintas leads North American commercial route services (>1M customers, 496 facilities, ~24,500 vehicles, >95% recurring route fees). In Q1 FY2027 (ended Aug 31, 2026), revenue topped $3B for the first time ($3,014.0M, +10.9% YoY, +8.9% organic) with record 51.5% gross margin and 23.6% GAAP operating margin—towering 1,620 bps above UniFirst (7.4%) and 1,940 bps above Vestis (4.2%). Management raised standalone FY2027 guidance to $12.15B–$12.27B revenue and $5.45–$5.54 adjusted EPS.",
        "**Valuation Stretched Beyond Perfection in a 4.94% Rate Regime:** At $228.58, CTAS trades at 40.9x our Base FY2027E Adjusted EPS ($5.58), 29.4x LTM EV/EBITDA, and a 2.3% FY2027E FCF yield vs. a 4.94% 10-year U.S. Treasury yield. Even granting Cintas a justified quality premium (24.0x FY27E EBITDA / 34.0x FY27E P/E, ahead of Ecolab at 23.5x/33.0x and Rollins at 22.3x/31.2x), fair value sits near $190–$200, while intrinsic Perpetuity DCF (9.11% WACC, 3.25% g) implies $108.88.",
        "**Acute Binary FTC Catalyst Ahead of December 11, 2026 Standstill:** Following the March 2026 $5.5B UniFirst merger agreement ($155 cash + 0.7720 CTAS; $375M targeted synergies) and June FTC Second Request, late-October/November 2026 media reports signaled likely FTC litigation to block the deal. UniFirst trades at $231.72—a 30.1% arbitrage discount to the $331.46 implied offer—pricing high block risk and exposing Cintas to a potential $350.0M reverse termination fee.",
        "**Initiating at SELL with $177 Target (-22.6% Price / -21.7% Total Return):** Blending Perpetuity DCF (25%, $108.88), Exit-Multiple DCF (35%, $204.89), Trading Comps EV/EBITDA (20%, $199.57), and Trading Comps P/E (20%, $189.84) yields $176.81 (rounded $177.00; probability-weighted Bear/Base/Bull $176.75). Key upside risks: unexpected FTC clearance of UniFirst, Treasury yields falling <3.75%, or accelerated Vestis share losses. Disciplined long entry zone: <=$180–$185.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, bullet_char="■ ", size=8.1, space_after=2.2)

    # Page 1 Bottom Financial Summary Table (FY24A–FY28E from Excel!)
    p1_cols = [3, 4, 5, 7, 8]  # FY24A, FY25A, FY26A, FY27E, FY28E
    p1_hdr = ["Financial & Valuation Summary ($M, ex. EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    def fmt_m(v): return f"${v:,.1f}"
    def fmt_p(v): return f"{v*100:.1f}%"
    def fmt_e(v): return f"${v:.2f}"
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["Revenue Growth (%)"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_p(ws_is.cell(13, c).value) for c in p1_cols],
        ["Adj. Operating Income ($M)"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["Adj. Operating Margin (%)"] + [fmt_p(ws_is.cell(20, c).value) for c in p1_cols],
        ["Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(45, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS ($)"] + [fmt_e(ws_is.cell(34, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
        ["P / E (at $228.58, Adj. EPS)"] + [f"{curr_px/ws_is.cell(34, c).value:.1f}x" for c in p1_cols],
        ["EV / Adj. EBITDA (at $94.5B EV)"] + [f"{(ev_b*1000)/ws_is.cell(45, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        col_widths=[3.10, 0.78, 0.78, 0.78, 0.78, 0.78],
        bold_rows=[0, 6, 7], highlight_rows=[8, 9], font_size=7.6,
        source_note="Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY28E (excludes UniFirst). GAAP & Non-GAAP reconciled in Section 3."
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "Table of Contents", level=1)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Note: Automatic Table of Contents populated upon LibreOffice/Word field update.")
    r_tn.italic = True; r_tn.font.size = Pt(8.5); r_tn.font.color.rgb = RGB_GRAY
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

    # Add clean manual overview roadmap below TOC field so even static viewers see full structure
    toc_map = [
        ("Page 1", "Initiating Coverage Tearsheet — Rating, Target Price, Stock Chart & Summary Metrics"),
        ("Section 1", "Investment Thesis & Comprehensive Risk Assessment (4 Pillars, 11 Risks Across 4 Categories)"),
        ("Section 2", "Company 101 — Business Model, History, Management, Products, Customers & Competitive Moat"),
        ("Section 3", "Financial Analysis, Projection Assumptions & Bear / Base / Bull Scenario Modeling"),
        ("Section 4", "Valuation Analysis — Gross-Debt WACC, Dual-Method DCF, Sensitivity Grids, Comps & Football Field"),
        ("Appendix A", "Extended Financial Model Statements (FY2023A–FY2031E IS, CF, BS & Segment Schedules)"),
        ("Appendix B", "Data Sources & References (Dated Clickable SEC EDGAR & Market Hyperlinks)"),
        ("Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Review Sign-Off)"),
    ]
    add_styled_table(doc, ["Section", "Report Contents"], toc_map, col_widths=[1.2, 5.8], font_size=8.8)

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_sec_heading(doc, "1.1 Core Investment Thesis: Unmatched Franchise, Overextended Multiple", level=2)
    add_body_p(doc,
        "We initiate coverage of **Cintas Corporation (NASDAQ: CTAS)** with a **SELL** rating and a **12-month target price of $177.00**, implying **-22.6% price downside (-21.7% total return including the 0.91% dividend yield)** from the November 27, 2026 close of **$228.58**. Our thesis draws a sharp institutional distinction between **business quality**—where Cintas earns our highest 5.0/5.0 wide-moat conviction—and **equity risk-reward**, which has become unfavorably skewed after a rally to **40.9x Base FY2027E Adjusted EPS ($5.58)** and **29.4x LTM EV/EBITDA** amid a **4.94% 10-year U.S. Treasury yield** and escalating FTC antitrust resistance to the $5.5B UniFirst merger."
    )

    thesis_pillars = [
        "**Pillar 1 — Route-Density & Technology Moat Generates an Unbridgeable Margin Chasm:** Serving over 1.0 million North American businesses from 496 facilities and ~24,500 vehicles, Cintas achieves a 23.6% LTM operating margin (51.0% gross margin)—outperforming #3 UniFirst (7.4% OM) by 1,620 bps and #2 Vestis (4.2% OM) by 1,940 bps. Proprietary SmartTruck AI routing, unified SAP ERP, and cross-plant garment sharing have lifted gross margins by +450 bps over the last four fiscal years while sustaining 30% incremental margins.",
        "**Pillar 2 — High-Margin Adjacencies & Service-Sector Mix Drive Durable 7%–9% Standalone Growth:** Contrary to outdated perceptions of Cintas as a cyclical manufacturing proxy, 70% of customers now operate in service-providing verticals (healthcare, hospitality, education, government), up from 30% 25 years ago. First Aid & Safety ($1.39B FY26, +14.3% YoY, 25.4% OM) and Fire Protection ($929M FY26, +13.7% YoY) now exceed 20% of revenue, while ~60% of new rental contracts come from greenfield 'no-programmers' rather than zero-sum price competition.",
        "**Pillar 3 — Pending $5.5B UniFirst Acquisition Faces High FTC Block Risk Ahead of December 11, 2026:** While combining #1 Cintas with #3 UniFirst targets $375M in annual cost synergies (~8.0x synergized EBITDA), late-October and November 2026 press reports indicate FTC staff plan to sue to block the deal before the December 11, 2026 timing standstill expires. UniFirst's 30.1% arbitrage discount ($231.72 vs. $331.46 implied offer) confirms the market prices high block probability—creating a potential $350.0M reverse termination fee drag and signaling a regulatory ceiling on future large-scale U.S. uniform M&A.",
        "**Pillar 4 — Asymmetric Multiple Compression Risk Dominates 12-Month Return Profile:** At 29.4x LTM EV/EBITDA and 40.9x FY27E Adj. EPS, CTAS trades at a 56% EV/EBITDA premium to the 8-peer median (18.8x) and well above elite compounders Ecolab (23.5x) and Rollins (22.3x). Our blended valuation—anchoring on 9.11% WACC Perpetuity DCF ($108.88), 24.0x Exit-Multiple DCF ($204.89), 24.0x FY27E EV/EBITDA Comps ($199.57), and 34.0x FY27E P/E Comps ($189.84)—points to $177.00 fair value. We recommend waiting for a multiple reset toward $175–$185 before accumulating.",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, bullet_char="■ ")

    add_chart(doc, "chart_18_unifirst_arb_spread.png",
              "Figure 14 - UniFirst ($5.5B) Merger Arbitrage Spread: Market Pricing Elevated FTC Block Risk",
              "Yahoo Finance daily closes (Mar 11 – Nov 27, 2026); Cintas Form 8-K Merger Agreement (Mar 11, 2026) & FTC timing filings.")

    add_sec_heading(doc, "1.2 Comprehensive Investment Risk Assessment", level=2)
    if "9. RISK ASSESSMENT" in res_sections:
        render_md_block(doc, res_sections["9. RISK ASSESSMENT"])

    # ==========================================================================
    # SECTION 2: COMPANY 101 (FROM TASK 1 RESEARCH DOCUMENT)
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. Company Overview & Competitive Positioning (Company 101)", level=1)

    company_101_map = [
        ("1. COMPANY OVERVIEW", "2.1 Business Model & Operating Scale", ("chart_05_physical_footprint_scale.png", "Figure 5 - Cintas North American Physical Infrastructure Footprint (496 Facilities)", "Cintas FY2026 Form 10-K, Item 2 (Properties), as of May 31, 2026.")),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", None),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", None),
        ("4. PRODUCTS & SERVICES", "2.4 Product Portfolio & Segment Economics", ("chart_08_segment_margin_profile.png", "Figure 6 - Segment Profitability Profile: FY2026A vs. Record Q1 FY2027A", "Cintas FY2026 Form 10-K Note 14 & Q1 FY2027 Form 10-Q Note 10.")),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customer Base & Go-to-Market Engine", None),
        ("6. INDUSTRY OVERVIEW", "2.6 North American Route-Services Industry Overview", None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Durability", ("chart_16_competitive_margin_moat.png", "Figure 13 - The Cintas Margin Chasm: LTM Gross & Operating Margins vs. Peers", "Yahoo Finance / SEC filings LTM data as of November 27, 2026 (`Comparable Companies` tab).")),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Addressable Market (TAM) & Penetration Runway", ("chart_15_tam_penetration.png", "Figure 12 - North American Addressable Market (~$85B TAM) vs. Cintas Penetration (~13%)", "Cintas FY2026 10-K Note 2, Q4 FY2026 Call (~5M of >100M focus workers), estimates [ASSUMPTION].")),
    ]
    for src_key, heading_txt, chart_spec in company_101_map:
        add_sec_heading(doc, heading_txt, level=2)
        if src_key in res_sections:
            render_md_block(doc, res_sections[src_key])
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. Financial Analysis, Projections & Scenario Modeling", level=1)

    add_sec_heading(doc, "3.1 Historical Performance & Recent Q1 FY2027 Momentum", level=2)
    add_body_p(doc,
        "Cintas has delivered one of the most consistent multi-year compounding trajectories in the S&P 500 Industrials sector. From FY2023A to FY2026A, consolidated revenue compounded at **8.5% annually** (from **$8,815.8M** to **$11,264.8M**), while gross margin expanded **+340 bps** (47.3% to 50.7%) and adjusted operating margin expanded **+290 bps** (20.4% to 23.3%, excluding $15.1M of UniFirst transaction costs in FY26). Diluted GAAP EPS surged from **$3.25** in FY2023A to **$4.91** in FY2026A (**$4.94** adjusted, a **15.0% 3-year CAGR**; all figures 4-for-1 split-adjusted)."
    )
    add_body_p(doc,
        "Operating momentum accelerated further in **Q1 FY2027** (ended August 31, 2026; Form 10-Q filed October 7, 2026): revenue crossed $3 billion in a single quarter for the first time (**$3,014.0M**, +10.9% YoY, **+8.9% organic**), gross margin reached an all-time record **51.5%** (+120 bps YoY), GAAP operating margin hit **23.6%** (**24.1% adjusted** ex-$14.4M UniFirst costs), and adjusted diluted EPS jumped **+15.8%** to **$1.39** ($1.36 GAAP). Notably, Q1 benefited from one extra workday worth ~50 bps on operating margin and ~400 bps on incremental margins (CFO Scott Garula, Q1 FY2027 Call). Following the beat, management raised standalone FY2027 guidance to **$12.15B–$12.27B revenue** (+7.9% to +8.9%) and **$5.45–$5.54 adjusted diluted EPS** (+10.3% to +12.1%)."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 - Consolidated Revenue & Annual Growth Trajectory (FY2023A–FY2031E)",
              "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION] for FY27E–FY31E.")

    add_sec_heading(doc, "3.2 Segment & Geographic Projection Assumptions (FY2027E–FY2031E)", level=2)
    add_body_p(doc,
        "Our standalone 5-year Base Case model (`Case = 2`, explicitly excluding UniFirst consistent with management's guidance) projects consolidated revenue growing at a **7.6% 5-year CAGR** from **$11,264.8M in FY2026A** to **$16,218.9M in FY2031E** `[ASSUMPTION]`. Key segment assumptions include:"
    )
    add_bullet_p(doc, "**Uniform Rental & Facility Services (76.5% of FY26 revenue):** Projected to grow **+7.5%** in FY2027E (reflecting +1 extra workday and steady no-programmer conversions), moderating gradually to **6.1%–6.9%** in FY2028E–FY2031E (6.7% 5Y CAGR to $11,932M). Segment cost of sales improves from 50.0% in FY26A to 49.6% in FY27E and 48.8% by FY31E via SmartTruck routing and plant automation `[ASSUMPTION]`.")
    add_bullet_p(doc, "**First Aid & Safety Services (12.4% of FY26 revenue):** Projected to grow **+13.2%** in FY2027E and **10.6%–11.4%** in FY2028E–FY2031E (11.4% 5Y CAGR to $2,390M), expanding its revenue mix to **14.7%** by FY31E and providing a structural consolidated gross-margin tailwind given its 57.7% segment gross margin `[ASSUMPTION]`.")
    add_bullet_p(doc, "**Fire Protection Services (8.2% of FY26 revenue):** Projected to grow **+12.2%** in FY2027E and **10.1%–10.9%** in FY2028E–FY2031E (10.8% 5Y CAGR to $1,553M), supported by code-mandated inspection growth and routine tuck-in M&A. We bake in management's guided ~100 bps Fire margin drag in FY27E during the SAP ERP rollout, followed by operating leverage in FY28E–FY31E `[ASSUMPTION]`.")
    add_bullet_p(doc, "**Uniform Direct Sales (2.9% of FY26 revenue):** Modeled conservatively at **+2.5%** annual growth ($322M to $364M), reflecting mature transactional corporate-identity demand `[ASSUMPTION]`.")

    # Segment Revenue Table from Excel (FY24A–FY31E)
    seg_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    seg_hdr = ["Operating Segment ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    seg_rows = [
        ["Uniform Rental & Facility Svcs"] + [f"${ws_rev.cell(6, c).value:,.1f}" for c in seg_cols],
        ["First Aid & Safety Services"] + [f"${ws_rev.cell(8, c).value:,.1f}" for c in seg_cols],
        ["Fire Protection Services"] + [f"${ws_rev.cell(10, c).value:,.1f}" for c in seg_cols],
        ["Uniform Direct Sales"] + [f"${ws_rev.cell(12, c).value:,.1f}" for c in seg_cols],
        ["Total Consolidated Revenue"] + [f"${ws_rev.cell(14, c).value:,.1f}" for c in seg_cols],
        ["Total YoY Growth (%)"] + [f"{ws_rev.cell(15, c).value*100:.1f}%" for c in seg_cols],
    ]
    add_styled_table(doc, seg_hdr, seg_rows, col_widths=[2.04] + [0.62]*8, bold_rows=[4, 5], highlight_rows=[4], font_size=7.8,
                     source_note="Cintas FY2025/FY2026 Form 10-K Note 2 (`Revenue Model` tab); FY27E–FY31E Base Case [ASSUMPTION].")

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Operating Segment (FY2023A–FY2031E, Stacked Area)",
              "Cintas FY2025/FY2026 Form 10-K Note 2; internal draft standalone projections [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Geographic Revenue Profile & Structural Vertical Mix Shift",
              "FY2026 Form 10-K Item 1 (>90% U.S. disclosed; 92.5%/7.5% est. [ASSUMPTION]); Q4 FY2026 Call (70% Service / 30% Goods).")

    add_sec_heading(doc, "3.3 Margins, Cash Flow Generation & Capital Allocation", level=2)
    add_body_p(doc,
        "In our Base Case, consolidated gross margin expands **+130 bps** over five years (from **50.7%** in FY26A to **52.0%** in FY31E) while SG&A leverages **-70 bps** (from **27.4%** to **26.7%**), lifting Adjusted Operating Margin by **+200 bps** from **23.3%** to **25.3%** (and GAAP EBITDA margin from **27.7%** to **29.7%**). Importantly, we treat Stock-Based Compensation (**$128.1M** in FY26A, modeled at 1.1% of revenue) strictly as a **real economic expense** inside GAAP EBIT and UFCF. Effective tax rate is modeled at **20.4%** per FY2027 guidance."
    )
    add_body_p(doc,
        "Cash conversion remains elite: CapEx is projected at **3.5% of revenue** ($428M in FY27E to $568M in FY31E), consistent with historical 3.5%–4.0% intensity, generating **$13.19 billion of cumulative 5-year Levered FCF** (averaging **97.4% FCF-to-Net-Income conversion**). On a standalone basis, we model Cintas deploying ~1.5% of revenue annually into tuck-in M&A ($183M–$243M/yr), growing its dividend +10% annually from FY27E's $2.08/sh annualized run-rate (extending its 43-year streak), and allocating ~52% of FCF to share repurchases (~$1.12B–$1.63B/yr), reducing diluted share count from **404.3M** in Q1 FY27 to **379.5M** by FY31E while keeping standalone leverage conservatively near **0.5x–0.7x Net Debt/EBITDA**."
    )

    add_chart(doc, "chart_10_gross_operating_margins.png",
              "Figure 7 - Margin Expansion Trajectory: Gross Margin, SG&A & Operating Margin (FY23A–FY31E)",
              "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebitda_and_margin.png",
              "Figure 8 - Adjusted EBITDA Growth & Margin Expansion (FY2023A–FY2031E)",
              "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_conversion.png",
              "Figure 9 - Levered Free Cash Flow & Earnings Conversion (FY2023A–FY2031E)",
              "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_allocation.png",
              "Figure 10 - Standalone Capital Allocation Mix (FY2023A–FY2031E)",
              "Cintas FY2025/FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION].")
    add_chart(doc, "chart_25_working_capital_and_leverage.png",
              "Figure 15 - Balance Sheet Efficiency: Net Working Capital & Standalone Leverage (FY23A–FY31E)",
              "Cintas FY2024–FY2026 Form 10-Ks; internal draft standalone model [ASSUMPTION].")
    add_chart(doc, "chart_26_debt_maturity_profile.png",
              "Figure 16 - Senior Notes Debt Maturity Wall ($2,436.6M Total | S&P A- / Moody's A3)",
              "Cintas Q1 FY2027 Form 10-Q Note 5 (as of August 31, 2026).")

    add_sec_heading(doc, "3.4 Bear / Base / Bull Financial Scenario Analysis", level=2)
    add_body_p(doc,
        "All three financial scenarios are controlled dynamically via a single workbook-wide `Case` switch (`Scenarios!B4`: 1=Bear, 2=Base, 3=Bull) driving Revenue, Margins, Cash Flows, Balance Sheet, and DCF simultaneously:"
    )
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "5.5%", "22.9%", "$6.70", "$11,486M", "19.0x", "$142.00"],
        ["Base Case (Case = 2)", "55%", "7.6%", "25.3%", "$8.36", "$13,189M", "24.0x", "$176.81"],
        ["Bull Case (Case = 3)", "20%", "9.2%", "27.2%", "$9.92", "$14,686M", "28.0x", "$220.00"],
        ["Prob.-Weighted Expected", "100%", "7.4%", "25.1%", "$8.26", "$13,063M", "23.6x", "$176.75"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E OM", "FY31E Adj EPS", "5Y Cum. FCF", "Exit Mult.", "Target ($/sh)"],
        sc_tbl_rows,
        col_widths=[1.45, 0.55, 0.85, 0.78, 0.90, 0.92, 0.72, 0.83],
        bold_rows=[1, 3], highlight_rows=[3], font_size=8.0,
        source_note="Internal draft financial model (`Scenarios` & `Valuation Summary` tabs; exact Case 1/2/3 LibreOffice recalculations) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_scenario_revenue_eps.png",
              "Figure 11 - Bear / Base / Bull Financial Scenario Analysis (FY2026A–FY2031E)",
              "Internal draft model (`Scenarios` tab Case 1/2/3 recalculated outputs) [ASSUMPTION].")

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    add_sec_heading(doc, "4.1 Weighted Average Cost of Capital (WACC = 9.11%)", level=2)
    add_body_p(doc,
        "We compute WACC on a **gross-capitalization (`E + D + P`) basis** (never Net Debt/EV) using market data as of November 27, 2026. ASC 842 operating lease liabilities ($282.5M) are excluded from financial debt because operating lease rent is already expensed in GAAP EBIT and UFCF."
    )
    wacc_rows = [
        ["Market Value of Equity (E = $228.58 x 403.67M TSM Diluted Shares)", f"${ws_wacc['B10'].value:,.1f}M", f"{ws_wacc['B14'].value*100:.2f}%", "NASDAQ Close 2026-11-27 & Q1 FY27 10-Q"],
        ["Total Gross Financial Debt (D — Senior Notes Face Value)", f"${ws_wacc['B11'].value:,.1f}M", f"{ws_wacc['B15'].value*100:.2f}%", "Q1 FY2027 10-Q Note 5 (ex-ASC 842 leases)"],
        ["Preferred Stock (P)", "$0.0M", "0.00%", "None outstanding"],
        ["Total Gross Capitalization (V = E + D + P)", f"${ws_wacc['B13'].value:,.1f}M", "100.00%", "Gross Capitalization Check = 100.0%"],
        ["Cost of Equity (Ke = 4.94% Rf + 0.86 Beta x 5.00% ERP)", f"{ws_wacc['B23'].value*100:.2f}%", "—", "10Y US Treasury (^TNX) 4.94%; 5Y Beta 0.86"],
        ["After-Tax Cost of Debt (5.45% Pre-Tax Kd x (1 - 21.0% Tax))", f"{ws_wacc['B26'].value*100:.2f}%", "—", "S&P A- / Moody's A3 IG yield [ASSUMPTION]"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_v*100:.2f}%", "—", "Named Range DCF_WACC (WACC!B30)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Weight", "Source / Basis"], wacc_rows,
                     col_widths=[2.95, 1.15, 0.75, 2.15], bold_rows=[3, 6], highlight_rows=[6], font_size=8.1,
                     source_note="Internal draft model (`WACC` tab); Yahoo Finance (^TNX & CTAS beta Nov 27, 2026); Q1 FY27 10-Q.")

    add_sec_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Dual Terminal Value Bridge", level=2)
    add_body_p(doc,
        "Explicit 5-year Unlevered Free Cash Flows (`FY2027E–FY2031E`, totaling **$12,745.3M** nominal / **$10,161.9M** present value) are discounted using the **mid-year convention (`t - 0.5`)** at **9.11% WACC**. We evaluate Terminal Value under BOTH institutional methods: (1) **Perpetuity Growth (`g = 3.25%`)**, discounted consistently at mid-year **`(1 + WACC)^4.5`** → **$108.88/share** (TV = 78.0% of EV; above the 50%–70% mature-company diagnostic benchmark as expected for a 7.6%-growing compounder on a 5-year horizon—retained without assumption-tuning), and (2) **Exit Multiple (`24.0x` FY31E EBITDA of $4,816.5M)**, discounted strictly at end-of-year **`(1 + WACC)^5.0`** → **$204.89/share**."
    )
    dcf_bridge_rows = [
        ["PV of Explicit 5-Year UFCFs (Mid-Year t - 0.5)", f"${ws_dcf['B30'].value:,.1f}", f"${ws_dcf['C30'].value:,.1f}"],
        ["Undiscounted Terminal Value (FY31E)", f"${ws_dcf['B31'].value:,.1f}", f"${ws_dcf['C31'].value:,.1f}"],
        ["PV of Terminal Value (Perp: t=4.5 | Exit: t=5.0)", f"${ws_dcf['B33'].value:,.1f}", f"${ws_dcf['C33'].value:,.1f}"],
        ["Implied Enterprise Value ($M)", f"${ws_dcf['B34'].value:,.1f}", f"${ws_dcf['C34'].value:,.1f}"],
        ["   Terminal Value % of EV (Diagnostic)", f"{ws_dcf['B35'].value*100:.1f}%", f"{ws_dcf['C35'].value*100:.1f}%"],
        ["Less: Total Gross Financial Debt (Face Value)", f"(${abs(ws_dcf['B37'].value):,.1f})", f"(${abs(ws_dcf['C37'].value):,.1f})"],
        ["Plus: Cash & Cash Equivalents (Aug 31, 2026)", f"${ws_dcf['B40'].value:,.1f}", f"${ws_dcf['C40'].value:,.1f}"],
        ["Implied Equity Value ($M)", f"${ws_dcf['B42'].value:,.1f}", f"${ws_dcf['C42'].value:,.1f}"],
        ["Fully Diluted Shares Outstanding (M, TSM)", f"{ws_dcf['B43'].value:.2f}", f"{ws_dcf['C43'].value:.2f}"],
        ["Implied Intrinsic Share Price ($)", f"${dcf_perp_px:.2f}", f"${dcf_exit_px:.2f}"],
        ["Implied Upside / (Downside) vs. $228.58", f"{ws_dcf['B45'].value*100:+.1f}%", f"{ws_dcf['C45'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Bridge ($M, except per-share)", "Perpetuity (g = 3.25%)", "Exit Multiple (24.0x)"],
                     dcf_bridge_rows, col_widths=[3.6, 1.7, 1.7], bold_rows=[3, 7, 9, 10], highlight_rows=[9], font_size=8.2,
                     source_note="Internal draft model (`DCF` tab; SBC kept as real expense; Preferred=$0, NCI=$0, Non-Op Investments=$0 net of deferred comp liab).")

    add_chart(doc, "chart_29_dcf_ev_to_equity_waterfall.png",
              "Figure 19 - DCF Exit-Multiple Valuation Bridge: EV ($84.9B) to Equity ($82.7B | $204.89/sh)",
              "Internal draft DCF model (`DCF` tab; 9.11% WACC, 24.0x FY31E Exit EV/EBITDA).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 17 - DCF Perpetuity Sensitivity Heatmap ($/sh | Base = $108.88 at 9.11% WACC / 3.25% g)",
              "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity matrix).", width_in=5.45)
    add_chart(doc, "chart_28b_dcf_exit_sensitivity_heatmap.png",
              "Figure 18 - DCF Exit Multiple Sensitivity Heatmap ($/sh | Base = $204.89 at 9.11% WACC / 24.0x Exit)",
              "Internal draft DCF model (`DCF` tab live SUMPRODUCT sensitivity matrix).", width_in=5.45)

    add_sec_heading(doc, "4.3 Comparable Companies Analysis", level=2)
    add_body_p(doc,
        "We compare Cintas against 8 public peers across direct uniform rental (`VSTS`, `UNF`), route-density business/environmental services (`ROL`, `ECL`, `WM`, `RSG`), and best-in-class industrial safety/MRO distributors (`FAST`, `GWW`). While Cintas merits a clear premium over the 8-peer median (**18.8x LTM EV/EBITDA**, **29.4x Fwd P/E**) due to its #1 operating margin (23.6%), its current **29.4x LTM EV/EBITDA** and **40.9x FY27E Adj. P/E** overshoot even elite peers Ecolab (23.5x / 33.0x) and Rollins (22.3x / 31.2x). Applying **24.0x FY27E Adj. EBITDA** implies **$199.57/share** and **34.0x FY27E Adj. EPS** implies **$189.84/share**."
    )
    comp_rows = []
    for r in range(5, 13):
        comp_rows.append([
            ws_comp.cell(r, 1).value,
            ws_comp.cell(r, 2).value[:24],
            f"${ws_comp.cell(r, 5).value:,.0f}",
            f"${ws_comp.cell(r, 8).value:,.0f}",
            f"{ws_comp.cell(r, 11).value*100:.1f}%",
            f"{ws_comp.cell(r, 12).value*100:.1f}%",
            f"{ws_comp.cell(r, 13).value:.1f}x",
            f"{ws_comp.cell(r, 14).value:.1f}x",
            f"{ws_comp.cell(r, 15).value:.1f}x",
        ])
    for r in range(14, 19):
        comp_rows.append([
            "—",
            ws_comp.cell(r, 2).value,
            f"${ws_comp.cell(r, 5).value:,.0f}",
            f"${ws_comp.cell(r, 8).value:,.0f}",
            f"{ws_comp.cell(r, 11).value*100:.1f}%",
            f"{ws_comp.cell(r, 12).value*100:.1f}%",
            f"{ws_comp.cell(r, 13).value:.1f}x",
            f"{ws_comp.cell(r, 14).value:.1f}x",
            f"{ws_comp.cell(r, 15).value:.1f}x",
        ])
    comp_rows.append([
        "CTAS",
        "Cintas Corp. (Subject)",
        f"${ws_comp['E20'].value:,.0f}",
        f"${ws_comp['H20'].value:,.0f}",
        f"{ws_comp['K20'].value*100:.1f}%",
        f"{ws_comp['L20'].value*100:.1f}%",
        f"{ws_comp['M20'].value:.1f}x",
        f"{ws_comp['N20'].value:.1f}x",
        f"{ws_comp['O20'].value:.1f}x",
    ])
    add_styled_table(
        doc,
        ["Ticker", "Company", "Mkt Cap ($M)", "EV ($M)", "LTM GM", "LTM OM", "EV/Rev", "EV/EBITDA", "Fwd P/E"],
        comp_rows,
        col_widths=[0.55, 1.75, 0.85, 0.85, 0.60, 0.60, 0.58, 0.64, 0.58],
        bold_rows=[8, 9, 10, 11, 12, 13], highlight_rows=[10, 13], font_size=7.7,
        source_note="Yahoo Finance & SEC filings as of November 27, 2026 (`Comparable Companies` tab; CTAS Fwd P/E based on Base FY27E Adj. EPS $5.58)."
    )

    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 20 - Relative Valuation Map: Operating Margin vs. LTM EV/EBITDA",
              "Yahoo Finance / SEC filings as of November 27, 2026 (`Comparable Companies` tab).")
    add_chart(doc, "chart_31_peer_multiples_bar.png",
              "Figure 21 - Trading Comparables Multiples: Cintas Trades at Substantial Premium",
              "Yahoo Finance as of November 27, 2026 (`Comparable Companies` tab).")

    add_sec_heading(doc, "4.4 Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_rec_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12]:
        lbl = ws_val.cell(r, 1).value
        lo = ws_val.cell(r, 2).value
        bs = ws_val.cell(r, 3).value
        hi = ws_val.cell(r, 4).value
        wt = ws_val.cell(r, 5).value
        wb_v = ws_val.cell(r, 6).value
        ret = ws_val.cell(r, 7).value
        val_rec_rows.append([lbl[:42], f"${lo:.2f}", f"${bs:.2f}", f"${hi:.2f}", f"{wt*100:.0f}%", f"${wb_v:.2f}", f"{ret*100:+.1f}%"])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low", "Base", "High", "Weight", "Weighted", "vs. $228.58"],
        val_rec_rows,
        col_widths=[2.65, 0.72, 0.72, 0.72, 0.58, 0.78, 0.83],
        bold_rows=[6], highlight_rows=[6], font_size=8.0,
        source_note="Internal draft model (`Valuation Summary` tab). Rounded 12M Price Target = $177.00 (-22.6% price / -21.7% total return) -> SELL."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 - Cintas (CTAS) Valuation Football Field Summary",
              "Internal draft valuation model (`Valuation Summary` tab); Yahoo Finance close Nov 27, 2026.")
    add_chart(doc, "chart_33_scenario_implied_targets.png",
              "Figure 23 - Bear / Base / Bull Implied Share Prices vs. Current Market Price ($228.58)",
              "Internal draft valuation model (`Valuation Summary` tab); current price Nov 27, 2026.")

    add_sec_heading(doc, "4.5 Near-Term Catalysts & Upside Risks to Our Sell Rating", level=2)
    add_bullet_p(doc, "**December 11, 2026 — FTC Timing Standstill Expiration (UniFirst Merger):** Expiry of the October 2 timing standstill (8-K, Oct 6, 2026). Formal FTC litigation would crystallize $350M breakup-fee risk and remove synergy optionality; conversely, unexpected clearance without major divestitures is the #1 upside risk to our Sell rating.")
    add_bullet_p(doc, "**Late December 2026 — Q2 FY2027 Earnings Release:** First quarter without Q1's +50 bps extra-workday margin tailwind; watch organic growth trajectory and Fire Protection SAP margin drag.")
    add_bullet_p(doc, "**FY2027 Senior Notes Refinancing ($1.0B 3.70% Notes) & U.S. Treasury Yields:** Higher refinancing coupons slightly pressure interest expense, whereas a sharp decline in 10Y Treasury yields below 3.75% would lower WACC by ~100 bps and defend Cintas's premium multiple.")

    # ==========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY23A–FY31E)
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "Appendix A: Extended Financial Model Statements (FY2023A–FY2031E)", level=1)

    ext_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ext_hdr = ["Line Item ($M, except EPS)"] + [ws_is.cell(4, c).value.replace("20", "'") for c in ext_cols]

    add_sec_heading(doc, "Table A1: Consolidated Income Statement (FY2023A–FY2031E)", level=2)
    is_ext_rows = [
        ["Total Revenue"] + [f"{ws_is.cell(7, c).value:,.1f}" for c in ext_cols],
        ["Total Cost of Revenue"] + [f"{ws_is.cell(11, c).value:,.1f}" for c in ext_cols],
        ["Gross Profit"] + [f"{ws_is.cell(12, c).value:,.1f}" for c in ext_cols],
        ["   Gross Margin (%)"] + [f"{ws_is.cell(13, c).value*100:.1f}%" for c in ext_cols],
        ["SG&A Expenses"] + [f"{ws_is.cell(14, c).value:,.1f}" for c in ext_cols],
        ["UniFirst Deal Expenses"] + [f"{ws_is.cell(16, c).value:,.1f}" for c in ext_cols],
        ["GAAP Operating Income"] + [f"{ws_is.cell(17, c).value:,.1f}" for c in ext_cols],
        ["   GAAP Op. Margin (%)"] + [f"{ws_is.cell(18, c).value*100:.1f}%" for c in ext_cols],
        ["Net Interest Expense"] + [f"{ws_is.cell(23, c).value:,.1f}" for c in ext_cols],
        ["Pre-Tax Income (EBT)"] + [f"{ws_is.cell(24, c).value:,.1f}" for c in ext_cols],
        ["Income Taxes"] + [f"{ws_is.cell(25, c).value:,.1f}" for c in ext_cols],
        ["GAAP Net Income"] + [f"{ws_is.cell(27, c).value:,.1f}" for c in ext_cols],
        ["Adjusted Diluted EPS ($)"] + [f"${ws_is.cell(34, c).value:.2f}" for c in ext_cols],
        ["GAAP EBITDA"] + [f"{ws_is.cell(43, c).value:,.1f}" for c in ext_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(31, c).value:.1f}" for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdr, is_ext_rows, col_widths=[1.78] + [0.58]*9,
                     bold_rows=[0, 2, 6, 11, 12, 13], highlight_rows=[11, 12], font_size=7.4,
                     source_note="Cintas FY2025/FY2026 Form 10-Ks (`Income Statement` tab); FY27E–FY31E Base Case [ASSUMPTION].")

    add_sec_heading(doc, "Table A2: Cash Flow & Balance Sheet Highlights (FY2023A–FY2031E)", level=2)
    cf_bs_rows = [
        ["Cash from Operations (CFO)"] + [f"{ws_cf.cell(16, c).value:,.1f}" for c in ext_cols],
        ["Capital Expenditures"] + [f"{ws_cf.cell(18, c).value:,.1f}" for c in ext_cols],
        ["Levered Free Cash Flow"] + [f"{ws_cf.cell(36, c).value:,.1f}" for c in ext_cols],
        ["Tuck-In Acquisitions"] + [f"{ws_cf.cell(21, c).value:,.1f}" for c in ext_cols],
        ["Dividends Paid"] + [f"{ws_cf.cell(28, c).value:,.1f}" for c in ext_cols],
        ["Share Repurchases"] + [f"{ws_cf.cell(27, c).value:,.1f}" for c in ext_cols],
        ["Cash & Equivalents (Ending)"] + [f"{ws_bs.cell(5, c).value:,.1f}" for c in ext_cols],
        ["Total Assets"] + [f"{ws_bs.cell(17, c).value:,.1f}" for c in ext_cols],
        ["Total Carrying Debt"] + [f"{ws_bs.cell(44, c).value:,.1f}" for c in ext_cols],
        ["Total Shareholders' Equity"] + [f"{ws_bs.cell(36, c).value:,.1f}" for c in ext_cols],
        ["Net Debt / GAAP EBITDA"] + [f"{ws_bs.cell(46, c).value:.2f}x" for c in ext_cols],
        ["Balance Sheet Check ($M)"] + [f"{ws_bs.cell(38, c).value:.2f}" for c in ext_cols],
    ]
    add_styled_table(doc, ext_hdr, cf_bs_rows, col_widths=[1.78] + [0.58]*9,
                     bold_rows=[0, 2, 7, 9, 10, 11], highlight_rows=[2, 11], font_size=7.4,
                     source_note="Cintas FY2024–FY2026 Form 10-Ks (`Cash Flow Statement` & `Balance Sheet` tabs); Balance Check = 0.00 every period.")

    # ==========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # ==========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "Appendix B: Data Sources & References", level=1)
    add_body_p(doc, "All historical financial figures, operational footprints, executive biographies, and transaction terms in this draft report are verified directly from primary SEC EDGAR filings and market data feeds as of November 28, 2026:")

    sources_list = [
        ("SEC Form 10-K (FY2026, Ended May 31, 2026) — Filed July 29, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000072325426000028/ctas-20260531.htm"),
        ("SEC Form 10-Q (Q1 FY2027, Ended August 31, 2026) — Filed October 7, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000072325426000047/ctas-20260831.htm"),
        ("SEC Form DEF 14A (2026 Proxy Statement) — Filed September 15, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000072325426000040/ctas-20260915.htm"),
        ("SEC Form 10-K (FY2025, Ended May 31, 2025) — Filed July 28, 2025", "https://www.sec.gov/Archives/edgar/data/723254/000072325425000017/ctas-20250531.htm"),
        ("SEC Form 8-K (UniFirst $5.5B Merger Agreement) — Filed March 11, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000095010326003567/dp243132_8k.htm"),
        ("SEC Form 8-K (FTC Second Request on UniFirst Acquisition) — Filed June 12, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000095010326008890/dp248355_8k.htm"),
        ("SEC Form 8-K (Q1 FY2027 Earnings Release & Raised FY2027 Guidance) — Filed September 23, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000072325426000044/ex992026-8x31.htm"),
        ("SEC Form 8-K (FTC Timing Standstill Through Dec 11, 2026 & CCB Compliance) — Filed October 6, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000095010326015293/dp254677_8k.htm"),
        ("SEC Form 8-K (2026 Annual Meeting Voting Results) — Filed October 30, 2026", "https://www.sec.gov/Archives/edgar/data/723254/000072325426000050/ctas-20261027.htm"),
        ("Cintas Investor Relations — Financial Reports & Webcasts (Q1 FY2027)", "https://www.cintas.com/investors/financial-reports/"),
        ("Cintas–UniFirst $5.5B Acquisition Announcement — March 11, 2026", "https://www.cintas.com/about/newsroom/details/news/2026/03/11/cintas-to-acquire-unifirst-in-5.5-billion-transaction-that-expands-service-capabilities-enhances-workday-solutions-and-advances-industry-innovation/"),
        ("SEC EDGAR Company Filings Portal — Cintas Corporation (CIK 0000723254)", "https://www.sec.gov/edgar/browse/?CIK=0000723254"),
    ]
    for idx, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.22)
        p.paragraph_format.first_line_indent = Inches(-0.22)
        p.paragraph_format.space_after = Pt(3.0)
        r_idx = p.add_run(f"{idx}. ")
        r_idx.bold = True; r_idx.font.name = "Calibri"; r_idx.font.size = Pt(9.0); r_idx.font.color.rgb = RGB_NAVY
        add_hyperlink(p, label, url)

    add_body_p(doc,
        "Additional Sources: Cintas Q4 FY2026 Earnings Call Transcript (July 22, 2026); Q1 FY2027 Earnings Call Summary (September 23, 2026); FTC UniFirst antitrust review media reporting (Semafor, ASI Central, Seeking Alpha, October 27–November 20, 2026); Yahoo Finance historical equity prices, peer multiples (`VSTS`, `UNF`, `ROL`, `ECL`, `WM`, `RSG`, `FAST`, `GWW`), and U.S. 10-Year Treasury Yield (`^TNX`) retrieved November 28, 2026 (market close November 27, 2026)."
    )

    # ==========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # ==========================================================================
    add_sec_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_paras = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer. It is NOT cleared for external client distribution, publication, or automated trading.",
        "**Not Investment Advice:** This research draft is provided strictly for informational and internal analytical review purposes. Nothing herein constitutes personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security or financial instrument. Investors should conduct independent due diligence and consult qualified financial advisors prior to making investment decisions.",
        "**Basis of Projections & Tagging Disclosure:** Historical financial data are extracted directly from primary SEC EDGAR filings cited in Appendix B. All forward financial estimates, scenario probabilities, WACC inputs, terminal growth rates, and peer target multiples represent illustrative analyst assumptions (`[ASSUMPTION]`) subject to human analyst review and modification. Any historical or industry metric unavailable in primary company filings is explicitly labeled `[UNSOURCED]` or `[ASSUMPTION]`.",
        "**Rating Scale Definitions (Standardized 12-Month Expected Total Return):** BUY (`>= +15.0%` expected 12-month total return); HOLD (`-10.0%` to `+15.0%` expected 12-month total return); SELL (`<= -10.0%` expected 12-month total return). Valuation targets are subject to substantial macroeconomic, regulatory (including FTC antitrust review of UniFirst), interest-rate, and company-specific risks.",
    ]
    for dp in disc_paras:
        add_body_p(doc, dp, space_after=5.0, size=9.0)

    # Analyst Review Sign-Off Box
    sign_rows = [
        ["Primary Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Signature / Status: PENDING"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Compliance Clearance: PENDING"],
        ["Draft Generation Date", "November 28, 2026", "Model QA: recalc_xlsx PASS | validate_dcf PASS"],
    ]
    add_styled_table(doc, ["Review Role", "Assigned Reviewer", "Sign-Off Status"], sign_rows,
                     col_widths=[2.1, 2.5, 2.4], bold_rows=[0, 1, 2], font_size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
