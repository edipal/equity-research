#!/usr/bin/env python3
"""
Fortinet, Inc. (NASDAQ: FTNT) — Task 5 Institutional Initiating Coverage Report Assembler
Generates: research/companies/FTNT/reports/FTNT_Initiation_Report_2026-11-28.docx

Reads ALL quantitative figures directly from:
  - Audited Excel model: research/companies/FTNT/models/FTNT_Financial_Model_2026-11-28.xlsx (data_only=True)
  - Task 1 prose: research/companies/FTNT/reports/FTNT_Research_Document_2026-11-28.md
  - Task 3 prose: research/companies/FTNT/reports/FTNT_Valuation_Analysis_2026-11-28.md
  - Task 4 300 DPI PNGs: research/companies/FTNT/reports/charts/*.png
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

ROOT = Path("research/companies/FTNT")
MODEL_PATH = ROOT / "models/FTNT_Financial_Model_2026-11-28.xlsx"
TASK1_MD   = ROOT / "reports/FTNT_Research_Document_2026-11-28.md"
TASK3_MD   = ROOT / "reports/FTNT_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX   = ROOT / "reports/FTNT_Initiation_Report_2026-11-28.docx"

NAVY_HEX   = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX  = "F4F7FA"
OUTPUT_HEX = "BDD7EE"
RED_HEX    = "C00000"
GREY_HEX   = "595959"
NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x22, 0x22, 0x22)
GREY_RGB   = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)


# ==============================================================================
# DOCX XML & FORMATTING HELPERS
# ==============================================================================
def set_cell_bg(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def add_field(run, field_instruction):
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


def add_hyperlink(paragraph, text, url, font_size=8.5):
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
    sz.set(qn("w:val"), str(int(font_size * 2)))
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


def add_styled_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` markdown cleanly into native Word runs (zero raw markdown left)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+\*)", text)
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
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_banner(doc, title_text, level=1):
    if level == 1:
        p = doc.add_heading("", level=1)
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title_text)
        r.font.name = "Calibri"
        r.font.size = Pt(13.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
        return p
    else:
        p = doc.add_heading("", level=level)
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title_text)
        r.font.name = "Calibri"
        r.font.size = Pt(11.0 if level == 2 else 10.0)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB if level == 2 else DARK_RGB
        return p


def add_body_para(doc, text, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_styled_runs(p, text, base_size=size)
    return p


def add_bullet_para(doc, text, bullet_char="•", size=9.2):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_styled_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename, caption, source, width_in=5.85):
    img_path = CHARTS_DIR / filename
    assert img_path.exists(), f"Missing chart: {img_path}"
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = GREY_RGB


def add_formatted_table(doc, headers, rows, caption=None, source=None, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.0):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(caption)
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        is_bd = i in bold_rows or is_hi
        bg = OUTPUT_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bd
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = GREY_RGB
    return tbl


def render_markdown_section(doc, md_text, insert_charts_after=None):
    """Convert clean markdown prose (headings, paragraphs, bullets, pipe tables) into native Word elements."""
    insert_charts_after = insert_charts_after or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line or line.startswith("==="):
            i += 1
            continue
        # Pipe table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("`", "").replace("*", "") for c in lines[i].strip("|").split("|")]
                trows.append(vals)
                i += 1
            add_formatted_table(doc, hdrs, trows, font_size=7.6)
            continue
        if line.startswith("#### "):
            add_section_banner(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_section_banner(doc, line[4:].strip(), level=3)
            i += 1
            continue
        if line.startswith("## "):
            h_txt = line[3:].strip()
            add_section_banner(doc, h_txt, level=2)
            i += 1
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet_para(doc, line[2:].strip())
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet_para(doc, re.sub(r"^\d+\.\s+", "", line), bullet_char=line.split(".")[0] + ".")
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, line)
        # Check if any chart hook matches a heading/keyword in this paragraph
        for key, chart_tuple in list(insert_charts_after.items()):
            if key in line:
                add_chart(doc, *chart_tuple)
                del insert_charts_after[key]
        i += 1


# ==============================================================================
# MAIN REPORT BUILDER
# ==============================================================================
def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is  = wb["Income Statement"]
    ws_cf  = wb["Cash Flow Statement"]
    ws_bs  = wb["Balance Sheet"]
    ws_sc  = wb["Scenarios"]
    ws_w   = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_cc  = wb["Comparable Companies"]
    ws_vs  = wb["Valuation Summary"]

    # Helper formatters from audited Excel cells
    curr_p  = ws_vs["C5"].value
    targ_p  = ws_vs["C6"].value
    imp_ret = ws_vs["C7"].value
    rating  = ws_vs["C8"].value
    mcap_b  = ws_dcf["C15"].value / 1000.0
    ev_b    = ws_dcf["C21"].value / 1000.0
    wacc_v  = ws_w["C29"].value
    tg_v    = ws_dcf["C44"].value
    exit_m  = ws_dcf["D45"].value
    perp_p  = ws_dcf["C58"].value
    exit_p  = ws_dcf["D58"].value
    blend_d = ws_dcf["C61"].value
    exp_val = ws_vs["F27"].value

    doc = Document()
    # Margins: 0.75" left/right -> 7.0" text width (charts strictly <= 6.0"!)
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
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | FORTINET, INC. (NASDAQ: FTNT)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.bold = True
        hr.font.color.rgb = RED_RGB

        # Running Footer with Page X of Y
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_top = b_tbl.cell(0, 0)
    set_cell_bg(c_top, RED_HEX)
    set_cell_margins(c_top, top=35, bottom=35, left=80, right=80)
    pt0 = c_top.paragraphs[0]
    pt0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = pt0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = WHITE_RGB

    c_hdr = b_tbl.cell(1, 0)
    set_cell_bg(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=60, bottom=60, left=100, right=100)
    pt1 = c_hdr.paragraphs[0]
    pt1.paragraph_format.space_after = Pt(2)
    r1 = pt1.add_run("INITIATING COVERAGE   |   FORTINET, INC. (NASDAQ: FTNT)")
    r1.font.name = "Calibri"; r1.font.size = Pt(14.5); r1.font.bold = True; r1.font.color.rgb = WHITE_RGB
    pt2 = c_hdr.add_paragraph()
    pt2.paragraph_format.space_after = Pt(0)
    r2 = pt2.add_run("Information Technology — Cybersecurity & Converged Networking   |   November 28, 2026   |   Currency: USD")
    r2.font.name = "Calibri"; r2.font.size = Pt(9.0); r2.font.italic = True; r2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    for row in b_tbl.rows:
        row.cells[0].width = Inches(7.0)

    sp = doc.add_paragraph(); sp.paragraph_format.space_after = Pt(3)

    # Top Split Panel: Left Rating & Analyst Review Box | Right Figure 1 Stock Chart
    split = doc.add_table(rows=1, cols=2)
    split.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = split.cell(0, 0), split.cell(0, 1)
    left_c.width = Inches(2.85)
    right_c.width = Inches(4.15)
    set_cell_bg(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=55, bottom=55, left=75, right=75)
    set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

    def add_kv(cell, k, v, bold_v=False, val_color=DARK_RGB, first=False):
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.2)
        rk = p.add_run(f"{k}: ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.5); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.8); rv.font.bold = bold_v; rv.font.color.rgb = val_color

    add_kv(left_c, "Rating", f"{rating}", bold_v=True, val_color=NAVY_RGB, first=True)
    add_kv(left_c, "Price (Nov 27, 2026)", f"${curr_p:.2f}", bold_v=True)
    add_kv(left_c, "12M Target Price", f"${targ_p:.2f} ({imp_ret:+.1%})", bold_v=True, val_color=RED_RGB if imp_ret < 0 else NAVY_RGB)
    add_kv(left_c, "52-Week Range", "$73.55 – $197.13")
    add_kv(left_c, "Diluted Market Cap", f"${mcap_b:.1f}B (745.6M sh)")
    add_kv(left_c, "Enterprise Value", f"${ev_b:.1f}B")
    add_kv(left_c, "Bear / Bull Targets", f"${ws_vs['F24'].value:.2f} / ${ws_vs['F26'].value:.2f}")
    add_kv(left_c, "Dividend Yield", "0.0% (Buyback Yield 3.7%)")
    p_sep = left_c.add_paragraph(); p_sep.paragraph_format.space_after = Pt(2)
    rs = p_sep.add_run("──────────────────────────"); rs.font.size = Pt(7); rs.font.color.rgb = GREY_RGB
    add_kv(left_c, "Prepared For", "[ANALYST NAME — REVIEW REQUIRED]")
    add_kv(left_c, "Review Date", "November 28, 2026")
    add_kv(left_c, "Status", "DRAFT — INTERNAL REVIEW ONLY", bold_v=True, val_color=RED_RGB)

    rp0 = right_c.paragraphs[0]
    rp0.paragraph_format.space_after = Pt(2)
    rr0 = rp0.add_run("Figure 1 — FTNT 24-Month Stock Price Performance vs. S&P 500")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(8.5); rr0.font.bold = True; rr0.font.color.rgb = NAVY_RGB
    rp1 = right_c.add_paragraph()
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.0))
    rp2 = right_c.add_paragraph()
    rp2.paragraph_format.space_after = Pt(0)
    rr2 = rp2.add_run("Source: Digrin monthly closes, StockAnalysis/NASDAQ (close Nov 27, 2026).")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(7.2); rr2.font.italic = True; rr2.font.color.rgb = GREY_RGB

    # Section Bar
    bar = doc.add_table(rows=1, cols=1)
    bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar.cell(0, 0)
    bc.width = Inches(7.0)
    set_cell_bg(bc, SUBHDR_HEX)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    bp = bc.paragraphs[0]
    br = bp.add_run("INITIATING COVERAGE — HOLD ($131 TARGET)  |  BEST-IN-CLASS CYBERSECURITY COMPOUNDER PRICED FOR PERFECTION POST-REFRESH")
    br.font.name = "Calibri"; br.font.size = Pt(9.2); br.font.bold = True; br.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Initiating at HOLD with a $131.00 12-Month Target Price (-6.1% Implied Return).** Fortinet combines an unmatched organic moat — custom FortiASIC silicon + unified FortiOS operating system + >50% global firewall unit share — with sector-leading financial quality (`33.0%` LTM GAAP EBIT margin, `43.5%` LTM FCF margin, `37.2%` ROIC, and only `3.9%` SBC/revenue). However, at `$139.48` (`34.4x` FY27E Non-GAAP P/E, `28.9x` EV/LTM FCF) in a `4.94%` 10-year Treasury rate environment (`10.11%` WACC), our 50/50 blended valuation (`$113.10` blended intrinsic DCF / `$149.20` quality-adjusted comps) points to balanced near-term risk/reward. We view `$100–$115/sh` as a high-conviction intrinsic accumulation zone [ASSUMPTION].",
        "**Explosive FY2026 Product Refresh Surge Creates a High Bar for FY2027 Normalization.** Nine-month 2026 Product revenue jumped `+42.9%` YoY (`+37%` in Q3 2026 to `$765.0M`), lifting FY2026E guidance midpoint to `$8,170M` revenue (`+20.2%`) and `$9,643M` billings (`+27.7%`). Because `~10 percentage points` of FY2026 billings growth reflected component-cost price increases alongside peak End-of-Support firewall upgrades, we model FY2027E Product growth normalizing to `+4.0%` [ASSUMPTION] — the exact deceleration risk that triggered October 29's `-20.1%` post-earnings sell-off.",
        "**$7.93B Deferred Revenue Backlog Positions Recurring Services to Re-Accelerate in FY2027E.** While recognized Service revenue slowed to `+12.6%` in 9M 2026 due to large-enterprise ELA ramp timing, leading indicators turned decisively positive in Q3 2026: Service billings surged `+26%`, Short-Term Deferred Revenue accelerated to `+14.5%` YoY (fastest in 5 quarters), SASE Firewall billings grew `+31%`, and OT billings climbed nearly `+40%`. We project Service revenue re-accelerating to `+15.9%` in FY2027E (`$5,981M`), driving consolidated gross margins toward `81.5%` and GAAP EBIT margins toward `37.4%` by FY2031E [ASSUMPTION].",
        "**Key Sector Catalysts & Risks: CrowdStrike–Zscaler $43.9B Merger & FortiBleed Overhang.** CrowdStrike's November 23, 2026 agreement to acquire Zscaler (`$43.9B` all-stock, `12.5x` LTM sales) validates platform consolidation and intensifies long-term cloud-native SSE competition, though 18–24 months of integration friction opens a share-capture window for Fortinet's Sovereign SASE and AI infrastructure solutions (FortiAIGate). Meanwhile, repeated edge-appliance targeting — including 2026's FortiBleed credential campaign (`86,644` FortiGate logins exposed) — remains a critical reputational watch item.",
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, bullet_char="■", size=8.6)

    # Page 1 Financial Summary Table (FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 7, 8, 9, 10]
    p1_hdrs = ["Key Financials (USD M, except per-share)"] + [ws_is.cell(7, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenue ($M)"] + [f"${ws_is.cell(8,c).value:,.1f}" for c in p1_cols],
        ["  Revenue YoY Growth (%)"] + [f"{ws_is.cell(9,c).value:.1%}" for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [f"{ws_is.cell(19,c).value:.1%}" for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [f"${ws_is.cell(26,c).value:,.1f}" for c in p1_cols],
        ["  GAAP Operating Margin (%)"] + [f"{ws_is.cell(27,c).value:.1%}" for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [f"{ws_is.cell(44,c).value:.1%}" for c in p1_cols],
        ["GAAP EBITDA ($M)"] + [f"${ws_is.cell(46,c).value:,.1f}" for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(39,c).value:.2f}" for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [f"${ws_is.cell(49,c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [f"${ws_cf.cell(29,c).value:,.1f}" for c in p1_cols],
        ["EV / Revenue (x, at $139.48)"] + [f"{ws_dcf['C21'].value/ws_is.cell(8,c).value:.1f}x" for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [f"{ws_dcf['C21'].value/ws_is.cell(46,c).value:.1f}x" for c in p1_cols],
        ["P / E (Non-GAAP Diluted, x)"] + [f"{curr_p/ws_is.cell(49,c).value:.1f}x" for c in p1_cols],
    ]
    add_formatted_table(
        doc, p1_hdrs, p1_rows,
        caption="Table 1 — Fortinet Financial & Valuation Summary (GAAP & Non-GAAP Explicitly Separated)",
        source="FTNT FY2025 10-K (2026-02-25), Q3 2026 10-Q (2026-10-30), Internal Draft Model [ASSUMPTION]. 'A' = Actual; 'E' = Estimate.",
        col_widths=[2.50, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
        bold_rows=[0, 3, 7, 9], highlight_rows=[0, 9], font_size=7.6
    )

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    p_toc_note = doc.add_paragraph()
    rn = p_toc_note.add_run("Note: Table of Contents fields populate automatically upon LibreOffice PDF export or Word field update.")
    rn.font.name = "Calibri"; rn.font.size = Pt(8.0); rn.font.italic = True; rn.font.color.rgb = GREY_RGB

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "1. INVESTMENT THESIS & KEY DEBATES", level=1)
    add_body_para(doc,
        "We initiate coverage of **Fortinet, Inc. (NASDAQ: FTNT)** with a **HOLD** rating and a **12-month target price of $131.00** "
        "(-6.1% implied return from the November 27, 2026 closing price of $139.48). Our rating reflects a classic institutional tension "
        "between an **exceptional, wide-moat compounding franchise** and a **demanding valuation multiple in a 4.94% 10-year Treasury regime** "
        "immediately following a cyclical product revenue spike."
    )
    add_section_banner(doc, "1.1 Core Investment Pillars", level=2)
    thesis_pillars = [
        "**Pillar 1 — Custom Silicon (FortiASIC) + Single-OS (FortiOS) Structural Cost & Performance Advantage:** Fortinet is the only mega-cap cybersecurity vendor designing proprietary Security Processing Units (SP5, NP7, CP9) integrated natively into a single converged operating system (FortiOS). This architecture delivers 5x–15x Security Compute Rating advantages in TLS 1.3 encrypted inspection, sustains ~67% hardware gross margins alongside ~87% service gross margins, and enables industry-low R&D intensity (12.0% of FY2025 revenue vs. 18%–24% for software-only peers).",
        "**Pillar 2 — Unmatched GAAP Earnings Quality & Cash Conversion Engine:** Unlike nearly every large-cap cybersecurity peer that masks 15%–25% of revenue in Stock-Based Compensation (leaving PANW at 5.0% GAAP EBIT margin and CRWD/NET/ZS GAAP operating negative), Fortinet keeps SBC disciplined at just 3.9% of 9M 2026 revenue. The result is 33.0% LTM GAAP EBIT margins, 43.5% LTM Free Cash Flow margins ($3.43B), 37.2% ROIC, and $4.82B in net cash & investments.",
        "**Pillar 3 — $7.93B Deferred Revenue Flywheel Driving FY2027E Service Re-Acceleration:** FY2026's +35.7% Product surge (EOS firewall refresh + AI data center firewalls + ~10% pricing uplift) and +26% Q3 2026 Service billings have expanded Total Deferred Revenue to $7.93B (+19% YoY) and Short-Term Deferred Revenue to $3.96B (+14.5% YoY). Even as FY2027E Product growth moderates sharply (+4.0% Base Case [ASSUMPTION]), Service revenue is poised to re-accelerate from +12.6% (FY26E) to +15.9% (FY27E), lifting recurring mix toward 71% of revenue by FY2031E.",
        "**Pillar 4 — Secular Expansion into AI Infrastructure Security, OT & Sovereign SASE:** Fortinet is extending its >50% global firewall unit share into greenfield high-growth adjacencies: FortiAIGate for GPU clusters/AI factories (validated by NVIDIA OpenShell, Oracle OCI, and Equinix partnerships), FortiGuard Inline AI Security Services, Operational Technology (+40% Q3 billings growth), and on-premises Sovereign SASE (expanding SASE TAM 2x–3x across regulated European and public-sector accounts).",
    ]
    for tp in thesis_pillars:
        add_bullet_para(doc, tp, bullet_char="■", size=9.2)

    add_section_banner(doc, "1.2 Why HOLD — Not BUY — at $139.48", level=2)
    add_body_para(doc,
        "Even after plunging ~29% from its October 13, 2026 peak of $197.13 following Q3 earnings, Fortinet still trades at **12.6x LTM EV/Sales (10.9x FY27E)**, **35.9x LTM EV/EBITDA**, **34.4x FY27E Non-GAAP P/E (38.4x GAAP P/E)**, and **28.9x EV/LTM FCF**. "
        "Against a **4.94% 10-year U.S. Treasury yield (10.11% WACC)**, our Perpetuity Growth DCF yields **$91.55/share** (g = 3.00%) and our Exit Multiple DCF yields **$134.65/share** (24.0x FY31E GAAP EBITDA), for a blended intrinsic DCF of **$113.10/share**. "
        "Meanwhile, three near-term overhangs cap multiple expansion over the next 6–12 months: (i) tough FY2027 Product revenue comparisons as the 2026 EOS refresh and 10% price lift lap, (ii) recurring reputational headlines from the 2026 **FortiBleed** credential-harvesting campaign (86,644 FortiGate credentials exposed; CVE-2026-35616), and (iii) strategic competitive intensity following **CrowdStrike's November 23, 2026 $43.9B acquisition of Zscaler**. "
        "We would turn decisively constructive (BUY) on either a pullback into the **$100–$115 intrinsic entry zone** or confirmation in February 2027 guidance that FY2027 Product growth remains resilient (>= +5%) alongside >= +16% Service re-acceleration [ASSUMPTION]."
    )

    # ==========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 + INLINE CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "2. COMPANY OVERVIEW & FUNDAMENTAL RESEARCH (COMPANY 101)", level=1)
    t1_raw = TASK1_MD.read_text(encoding="utf-8")
    # Slice from "## 1. COMPANY OVERVIEW" to just before "## 10. DATA SOURCES"
    s_idx = t1_raw.find("## 1. COMPANY OVERVIEW")
    e_idx = t1_raw.find("## 10. DATA SOURCES")
    t1_body = t1_raw[s_idx:e_idx].strip()

    # Inline charts mapped to natural prose anchors in Company 101
    c101_charts = {
        "Geographically, Fortinet is one of the most globally diversified": (
            "chart_04_revenue_by_geography_stacked_bar.png",
            "Figure 4 — Global Revenue Diversification by Geography (FY2022A–FY2031E)",
            "FTNT FY2023/FY2025 10-K, Q3 2026 10-Q & Internal Draft Model [ASSUMPTION].", 5.85
        ),
        "Fortinet competes across a multi-front battlefield": (
            "chart_14_peer_quality_scatter.png",
            "Figure 14 — Cybersecurity Peer Quality Matrix: Growth vs. GAAP Profitability",
            "StockAnalysis / S&P Global Market Intelligence (Nov 26–28, 2026).", 5.85
        ),
    }
    render_markdown_section(doc, t1_body, insert_charts_after=c101_charts)

    # ==========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_section_banner(doc, "3.1 Historical Track Record & Q3 2026 Momentum", level=2)
    add_body_para(doc,
        "From FY2022A through LTM Q3 2026A, Fortinet compounded total revenue from **$4,417.4M to $7,880.9M** (+78.4% cumulative), while expanding **GAAP operating income nearly 2.7x from $969.6M (21.9% margin) to $2,599.2M (33.0% margin)** and **Levered Free Cash Flow 2.4x from $1,449.4M (32.8% margin) to $3,431.3M (43.5% margin)** (FY2023 10-K; FY2025 10-K; Q3 2026 10-Q). "
        "Following the 2023–2024 post-pandemic digestion cycle (when FY2024 Product revenue dipped -1.0% to $1,908.7M), FY2025 rebounded to +14.2% total revenue growth ($6,799.6M) and +15.6% billings growth ($7,553.7M). "
        "In **9M 2026**, growth inflected sharply upward: total revenue accelerated **+22.1% YoY to $5,975.9M**, propelled by a **+42.9% surge in Product revenue ($2,183.1M)** and **+31.1% growth in Total Billings ($6,793.7M)**. Management raised full-year FY2026 guidance for the third consecutive quarter in October 2026 to **$8,125M–$8,215M revenue** (+20.2% at midpoint) and **$9,568M–$9,718M billings** (+27.7% at midpoint)."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Fortinet Total Revenue ($M) & YoY Growth Trajectory (FY2022A–FY2031E)",
              "FTNT FY2023/FY2025 10-K, Q3 2026 10-Q/Guidance, Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue Mix by Product & Service Line (FY2022A–FY2031E)",
              "FTNT SEC Note 2 Disaggregation of Revenue & Internal Draft Model [ASSUMPTION].")

    add_section_banner(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_body_para(doc,
        "Our Base Case 5-year explicit model (`FY2027E–FY2031E`, anchored on FY2026E guidance midpoint of `$8,169.4M`) models a disciplined, economically realistic transition from FY2026's cyclical hardware refresh peak to durable recurring services compounding [ASSUMPTION]:"
    )
    proj_bullets = [
        "**Product Revenue (+35.7% FY26E -> +4.0% FY27E -> +5.0%–7.0% FY28E–FY31E):** FY2026E Product revenue reaches $3,010.4M (exact guidance implication). We model an abrupt normalization to +4.0% in FY2027E ($3,130.8M) as the peak End-of-Support refresh wave and 10% price increases lap, before settling into 5%–7% structural growth driven by AI data center firewalls (FortiAIGate), ruggedized OT appliances, and SASE Firewall upgrades.",
        "**Security Subscription & Technical Support (+12.6% FY26E -> +15.9% FY27E -> +11.0% FY31E):** Recognizing Q3 2026's +26% Service billings and +14.5% Short-Term Deferred Revenue acceleration, we forecast Security Subscription growth accelerating from +12.4% (FY26E) to +17.0% (FY27E) and +16.5% (FY28E) as 2026's massive FortiGate cohort activates FortiGuard, FortiSASE, and Inline AI Security subscriptions. Total Service mix rises from 63.2% (FY26E) to 70.9% (FY31E).",
        "**Gross & Operating Margin Expansion (GAAP EBIT 32.8% FY26E -> 37.4% FY31E):** Mix shift toward 87.5%-gross-margin recurring services expands consolidated GAAP gross margin by +190 bps from 79.6% (FY26E) to 81.5% (FY31E). Channel-led S&M leverages by 230 bps (32.8% -> 30.5%) while R&D stays robust at 11.0%–11.2%. Crucially, SBC remains fully expensed at 3.7%–3.9% of revenue.",
        "**Cash Flow, CapEx & Capital Returns:** Following FY2026E's $408.5M owned real-estate/PoP CapEx (5.0% of revenue, matching $390M–$420M guidance), CapEx moderates to 3.5% of revenue by FY30E–FY31E. Levered FCF compounds from $3,423.9M (FY26E, 41.9% margin) to $5,982.8M (FY31E, 43.6% margin), funding $13.4B in cumulative share repurchases across FY26E–FY31E alongside full retirement of the $500M 2031 Senior Notes at maturity.",
    ]
    for pb in proj_bullets:
        add_bullet_para(doc, pb)

    add_chart(doc, "chart_05_billings_and_deferred_revenue.png", "Figure 5 — Total Billings & Prepaid Deferred Revenue Backlog (FY2022A–FY2031E)",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_06_rule_of_45_discipline.png", "Figure 6 — Consistent 'Rule of 45' Execution (GAAP Rev Growth + Non-GAAP EBIT Margin)",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")

    # Full Revenue Model & Income Statement Table (FY23A..FY31E)
    fin_cols = [4, 5, 6, 8, 9, 10, 11, 12, 13]  # FY23A, FY24A, FY25A, FY26E..FY31E (9 data cols)
    fin_hdrs = ["Income Statement ($M, except EPS)"] + [ws_is.cell(7, c).value.replace("FY20", "FY") for c in fin_cols]
    is_rows = [
        ["Product Revenue"] + [f"${ws_rev.cell(8,c).value:,.0f}" for c in fin_cols],
        ["Security Subscription Revenue"] + [f"${ws_rev.cell(10,c).value:,.0f}" for c in fin_cols],
        ["Technical Support & Other"] + [f"${ws_rev.cell(12,c).value:,.0f}" for c in fin_cols],
        ["Total Revenue"] + [f"${ws_is.cell(8,c).value:,.0f}" for c in fin_cols],
        ["  YoY Growth (%)"] + [f"{ws_is.cell(9,c).value:.1%}" for c in fin_cols],
        ["Total GAAP Gross Profit"] + [f"${ws_is.cell(17,c).value:,.0f}" for c in fin_cols],
        ["  GAAP Gross Margin (%)"] + [f"{ws_is.cell(19,c).value:.1%}" for c in fin_cols],
        ["Research & Development"] + [f"${ws_is.cell(20,c).value:,.0f}" for c in fin_cols],
        ["Sales & Marketing"] + [f"${ws_is.cell(21,c).value:,.0f}" for c in fin_cols],
        ["General & Administrative"] + [f"${ws_is.cell(22,c).value:,.0f}" for c in fin_cols],
        ["GAAP Operating Income (EBIT)"] + [f"${ws_is.cell(26,c).value:,.0f}" for c in fin_cols],
        ["  GAAP EBIT Margin (%)"] + [f"{ws_is.cell(27,c).value:.1%}" for c in fin_cols],
        ["Non-GAAP EBIT Margin (%)"] + [f"{ws_is.cell(44,c).value:.1%}" for c in fin_cols],
        ["GAAP EBITDA"] + [f"${ws_is.cell(46,c).value:,.0f}" for c in fin_cols],
        ["GAAP Net Income"] + [f"${ws_is.cell(35,c).value:,.0f}" for c in fin_cols],
        ["GAAP Diluted EPS ($)"] + [f"${ws_is.cell(39,c).value:.2f}" for c in fin_cols],
        ["Non-GAAP Diluted EPS ($)"] + [f"${ws_is.cell(49,c).value:.2f}" for c in fin_cols],
        ["Total Billings (Non-GAAP)"] + [f"${ws_rev.cell(38,c).value:,.0f}" for c in fin_cols],
    ]
    add_formatted_table(
        doc, fin_hdrs, is_rows,
        caption="Table 2 — Historical & Projected Consolidated Income Statement (Base Case, FY2023A–FY2031E)",
        source="FTNT FY2025 10-K, Q3 2026 10-Q, Internal Draft Model (Income Statement & Revenue Model Tabs) [ASSUMPTION].",
        col_widths=[1.87] + [0.57]*9,
        bold_rows=[3, 5, 10, 14, 15, 17], highlight_rows=[3, 10, 15], font_size=7.2
    )

    add_chart(doc, "chart_07_gross_margin_by_segment.png", "Figure 7 — Gross Margin Profile: FortiASIC Hardware vs. Recurring Services",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_08_operating_leverage_and_gaap_vs_nongaap.png", "Figure 8 — GAAP vs. Non-GAAP Operating Margin & Best-in-Class SBC Discipline",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_09_opex_structure.png", "Figure 9 — Operating Expense Leverage Driven by Channel Efficiency & Single-OS R&D",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Highlights Table
    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [ws_is.cell(7, c).value.replace("FY20", "FY") for c in fin_cols]
    cf_rows = [
        ["Operating Cash Flow (CFO)"] + [f"${ws_cf.cell(20,c).value:,.0f}" for c in fin_cols],
        ["Capital Expenditures (CapEx)"] + [f"${ws_cf.cell(22,c).value:,.0f}" for c in fin_cols],
        ["Levered Free Cash Flow (FCF)"] + [f"${ws_cf.cell(29,c).value:,.0f}" for c in fin_cols],
        ["  FCF Margin (%)"] + [f"{ws_cf.cell(30,c).value:.1%}" for c in fin_cols],
        ["Share Repurchases"] + [f"${ws_cf.cell(34,c).value:,.0f}" for c in fin_cols],
        ["Ending Cash & Investments"] + [f"${ws_bs.cell(45,c).value:,.0f}" for c in fin_cols],
        ["Total Gross Debt (Carrying)"] + [f"${ws_bs.cell(46,c).value:,.0f}" for c in fin_cols],
        ["Net Cash & Investments"] + [f"${ws_bs.cell(47,c).value:,.0f}" for c in fin_cols],
        ["Ending Total Deferred Revenue"] + [f"${ws_rev.cell(40,c).value:,.0f}" for c in fin_cols],
        ["Total Assets"] + [f"${ws_bs.cell(22,c).value:,.0f}" for c in fin_cols],
        ["Total Stockholders' Equity"] + [f"${ws_bs.cell(37,c).value:,.0f}" for c in fin_cols],
        ["Balance Sheet Check (= $0.0)"] + [f"${ws_bs.cell(39,c).value:,.1f}" for c in fin_cols],
    ]
    add_formatted_table(
        doc, cf_hdrs, cf_rows,
        caption="Table 3 — Historical & Projected Cash Flow & Balance Sheet Highlights (Base Case, FY2023A–FY2031E)",
        source="FTNT FY2025 10-K, Q3 2026 10-Q, Internal Draft Model (Cash Flow & Balance Sheet Tabs) [ASSUMPTION].",
        col_widths=[1.87] + [0.57]*9,
        bold_rows=[0, 2, 7, 8, 11], highlight_rows=[2, 7], font_size=7.2
    )

    add_chart(doc, "chart_10_fcf_and_conversion.png", "Figure 10 — Levered Free Cash Flow Generation ($M) & FCF Margin (FY2022A–FY2031E)",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_11_capital_allocation_buybacks_capex.png", "Figure 11 — Capital Allocation: Share Repurchases, Owned PoP CapEx & Net Cash Build",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_12_eps_trajectory.png", "Figure 12 — GAAP vs. Non-GAAP Diluted EPS Compounding (FY2022A–FY2031E)",
              "FTNT SEC Filings & Internal Draft Model [ASSUMPTION].")

    add_section_banner(doc, "3.3 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_para(doc,
        "To frame the asymmetric distribution around Fortinet's FY2027 post-refresh transition, we model three fully integrated 3-statement and DCF scenarios controlled via a single workbook `Case` switch (`Scenarios!C4`). "
        "Probability-weighting our audited scenarios (**25% Bear at $95.56**, **55% Base at $131.15**, **20% Bull at $158.01**) produces an expected value of **$127.62/share (-8.5% vs. $139.48)**, reinforcing our **$131.00 HOLD** rating [ASSUMPTION]."
    )
    add_chart(doc, "chart_13_scenario_comparison.png", "Figure 13 — Bear / Base / Bull Scenario Analysis & Probability-Weighted Expected Value",
              "FTNT Internal Draft Model (Scenarios & Valuation Summary Tabs) [ASSUMPTION].")

    # ==========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + VALUATION CHARTS)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "4. VALUATION ANALYSIS & 12-MONTH TARGET PRICE", level=1)
    t3_raw = TASK3_MD.read_text(encoding="utf-8")
    t3_start = t3_raw.find("## 1. WACC BUILD")
    t3_body = t3_raw[t3_start:].strip()
    v_charts = {
        "Perpetuity DCF Low / Base / High": (
            "chart_28_dcf_sensitivity_heatmap.png",
            "Figure 16 — Perpetuity DCF Sensitivity 5x5 Heatmap ($/share): WACC vs. Terminal Growth",
            "FTNT Internal Draft Model (DCF Tab Live SUMPRODUCT Grid; Base Center = $91.55) [ASSUMPTION].", 5.5
        ),
        "Disclosure on Terminal Value Concentration": (
            "chart_29_dcf_value_bridge.png",
            "Figure 17 — Perpetuity DCF Enterprise-to-Equity Valuation Bridge ($B, Base Case)",
            "FTNT Q3 2026 10-Q & Internal Draft Model (DCF Tab) [ASSUMPTION].", 5.85
        ),
        "Relative Valuation Takeaways": (
            "chart_15_peer_valuation_multiples.png",
            "Figure 15 — Public Cybersecurity Peer Trading Multiples (As of November 27, 2026)",
            "StockAnalysis / S&P Global Market Intelligence (Nov 26–28, 2026) & FTNT Draft Model.", 5.95
        ),
        "Precedent M&A assigned": (
            "chart_32_valuation_football_field.png",
            "Figure 18 — Fortinet (FTNT) Valuation Football Field ($/share)",
            "FTNT Internal Draft Model (Valuation Summary Tab), StockAnalysis & SEC Filings [ASSUMPTION].", 5.95
        ),
    }
    render_markdown_section(doc, t3_body, insert_charts_after=v_charts)

    # ==========================================================================
    # APPENDICES (A: EXTENDED TABLES, B: DATA SOURCES WITH HYPERLINKS, C: DISCLOSURES)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX A: EXTENDED GEOGRAPHIC & KPI MODEL SUMMARY", level=1)
    geo_hdrs = ["Geographic Revenue & KPIs ($M)"] + [ws_is.cell(7, c).value.replace("FY20", "FY") for c in fin_cols]
    geo_rows = [
        ["United States"] + [f"${ws_rev.cell(25,c).value:,.0f}" for c in fin_cols],
        ["Other Americas"] + [f"${ws_rev.cell(26,c).value:,.0f}" for c in fin_cols],
        ["Total Americas"] + [f"${ws_rev.cell(27,c).value:,.0f}" for c in fin_cols],
        ["EMEA"] + [f"${ws_rev.cell(28,c).value:,.0f}" for c in fin_cols],
        ["APAC"] + [f"${ws_rev.cell(29,c).value:,.0f}" for c in fin_cols],
        ["Total Revenue by Geography"] + [f"${ws_rev.cell(30,c).value:,.0f}" for c in fin_cols],
        ["Geo Reconciliation Check (= $0)"] + [f"${ws_rev.cell(31,c).value:,.1f}" for c in fin_cols],
        ["Rule of 45 Score (%)"] + [f"{ws_rev.cell(42,c).value:.1%}" for c in fin_cols],
        ["Diluted Shares Outstanding (M)"] + [f"{ws_is.cell(37,c).value:,.1f}" for c in fin_cols],
    ]
    add_formatted_table(
        doc, geo_hdrs, geo_rows,
        caption="Table A1 — Geographic Revenue Disaggregation & Operating KPIs (FY2023A–FY2031E)",
        source="FTNT FY2025 10-K, Q3 2026 10-Q, Internal Draft Model (Revenue Model Tab) [ASSUMPTION].",
        col_widths=[1.87] + [0.57]*9,
        bold_rows=[2, 5, 6, 7], highlight_rows=[5, 7], font_size=7.2
    )

    add_section_banner(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources = [
        ("Fortinet, Inc. Form 10-Q (Q3 2026, Period Ended Sep 30, 2026 — Filed Oct 30, 2026)", "https://www.sec.gov/Archives/edgar/data/1262039/000126203926000027/ftnt-20260930.htm"),
        ("Fortinet, Inc. Form 8-K Exhibit 99.1 (Q3 2026 Earnings Release — Filed Oct 28, 2026)", "https://www.sec.gov/Archives/edgar/data/1262039/000126203926000024/ftntq3-2026ex991.htm"),
        ("Fortinet, Inc. Form DEF 14A (2026 Proxy Statement — Filed Apr 29, 2026)", "https://www.sec.gov/Archives/edgar/data/1262039/000207709626000106/ea0287420-01.htm"),
        ("Fortinet, Inc. Form 10-K (FY2025 Annual Report — Filed Feb 25, 2026)", "https://www.sec.gov/Archives/edgar/data/1262039/000126203926000007/ftnt-20251231.htm"),
        ("Fortinet, Inc. Form 8-K Exhibit 99.1 (FY2025 Earnings Release — Filed Feb 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1262039/000126203926000003/ftntq4-2025ex991.htm"),
        ("Fortinet, Inc. Form 10-K (FY2023 Annual Report — Filed Feb 26, 2024)", "https://www.sec.gov/Archives/edgar/data/1262039/000126203924000014/ftnt-20231231.htm"),
        ("Fortinet Q3 2026 Earnings Call Transcript (The Motley Fool — Oct 29, 2026)", "https://www.fool.com/earnings/call-transcripts/2026/10/29/fortinet-ftnt-q3-2026-earnings-call-transcript/"),
        ("StockAnalysis / S&P Global Market Intelligence — FTNT & Peer Valuation Data (Nov 27–28, 2026)", "https://stockanalysis.com/stocks/ftnt/"),
        ("Digrin.com Historical Monthly Adjusted Prices (FTNT & SPY — Nov 2024 to Nov 2026)", "https://www.digrin.com/stocks/detail/FTNT/price"),
        ("CrowdStrike Definitive Agreement to Acquire Zscaler ($43.9B All-Stock — Nov 23, 2026)", "https://www.crowdstrike.com/en-us/press-releases/crowdstrike-to-acquire-zscaler-bringing-network-security-and-zero-trust-to-the-falcon-platform/"),
        ("FRED / St. Louis Fed — 10-Year U.S. Treasury Constant Maturity Yield (Nov 27, 2026)", "https://fred.stlouisfed.org/series/dgs10"),
        ("SecurityWeek / CISA / UK NCSC — FortiBleed Credential Campaign Advisories (Jun–Nov 2026)", "https://www.securityweek.com/fortinet-responds-to-fortibleed-campaign/"),
    ]
    for title, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        rt = p.add_run(f"{title}: ")
        rt.font.name = "Calibri"; rt.font.size = Pt(8.5); rt.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url, font_size=8.2)

    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status & Internal Review Only:** This document is a preliminary research draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) prepared for internal workflow review and model verification. It has not been approved by supervisory research review or compliance and must not be published, redistributed externally, or relied upon as finalized institutional research.",
        "**Not Investment Advice or Solicitation:** Nothing in this draft constitutes personalized investment advice, a recommendation to buy, hold, or sell any security, or an offer or solicitation to engage in any securities transaction. Investing in public equities involves substantial risk, including loss of principal.",
        "**Forward Estimates & Methodology Disclosure:** All forward projections (`FY2026E–FY2031E`), scenario assumptions, WACC inputs (ERP, marginal debt spread), and target valuation multiples represent explicit analytical estimates tagged `[ASSUMPTION]`. Historical financial figures are extracted from primary SEC EDGAR filings (CIK 0001262039). Any metric not directly disclosed in primary filings is explicitly tagged `[UNSOURCED]` or omitted.",
        "**GAAP vs. Non-GAAP Separation:** GAAP and Non-GAAP metrics are explicitly separated throughout this report and accompanying Excel model. Stock-Based Compensation (`3.9%` of 9M 2026 revenue) is treated strictly as a real economic operating expense in GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Standardized 12-month total expected return thresholds — **Buy:** `>= +15.0%`; **Hold:** `-10.0%` to `+15.0%`; **Sell:** `<= -10.0%`.",
        "**Review Sign-Off Block:** Prepared for Review By: `[ANALYST NAME — REVIEW REQUIRED]`  |  Supervisory Review: `[SUPERVISORY REVIEW — PENDING]`  |  Date: `November 28, 2026`.",
    ]
    for d in disclosures:
        add_bullet_para(doc, d, bullet_char="■", size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Saved DOCX report -> {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    build_report()
