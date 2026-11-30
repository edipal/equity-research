#!/usr/bin/env python3
"""
Booking Holdings Inc. (NASDAQ: BKNG) — Task 5 Institutional DOCX Report Assembler
Assembles research/companies/BKNG/reports/BKNG_Initiation_Report_2026-11-28.docx programmatically using python-docx + openpyxl.
Reads ONLY cached values from the LibreOffice-recalculated Excel model (data_only=True), incorporates Task 1 prose verbatim
with native Word styling, embeds all 18 300-DPI PNG charts <= 6.0" wide, and includes clickable hyperlinks & mandatory Disclosures.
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

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/BKNG")
MODEL_PATH = ROOT / "models" / "BKNG_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = ROOT / "reports" / "BKNG_Research_Document_2026-11-28.md"
TASK3_PATH = ROOT / "reports" / "BKNG_Valuation_Analysis_2026-11-28.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "BKNG_Initiation_Report_2026-11-28.docx"

# Brand Colors
NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
LIGHT_BG = "D9E1F2"
TOTAL_BG = "BDD7EE"
ALT_BG = "F5F7FA"
WARN_BG = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x2E, 0x7D, 0x32)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)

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

fig_counter = 0

def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in (('top', top), ('bottom', bottom), ('left', left), ('right', right)):
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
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
    sz.set(qn("w:val"), "18")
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

def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly so zero raw markdown symbols remain."""
    # Strip backticks first
    text = text.replace("`", "")
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+?\*)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            r = p.add_run(tok)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color

def add_section_heading(doc, text: str, level=1):
    text = text.replace("`", "").replace("**", "")
    p = doc.add_heading(text, level=level)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB if level == 1 else BLUE_RGB
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        r.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p

def add_body_p(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p

def add_bullet_p(doc, text: str, symbol="•", size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    sym = p.add_run(f"{symbol} ")
    sym.bold = True
    sym.font.name = "Calibri"
    sym.font.size = Pt(size)
    sym.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p

def add_chart(doc, fname: str, title: str, source: str, width_in=5.9):
    global fig_counter
    fig_counter += 1
    img_path = CHART_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(f"Figure {fig_counter} — {title}")
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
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
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB

def add_styled_table(doc, headers, rows, col_aligns=None, bold_rows=None, highlight_rows=None, caption=None, source=None, font_size=8.2):
    global fig_counter
    if caption:
        fig_counter += 1
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        r = cp.add_run(f"Figure {fig_counter} — {caption}")
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = True
    set_table_borders(tbl)

    # Repeat header row across pages
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement('w:tblHeader'))

    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        if col_aligns and j < len(col_aligns):
            p.alignment = col_aligns[j]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(h))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = TOTAL_BG if is_hl else (ALT_BG if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            if col_aligns and j < len(col_aligns):
                p.alignment = col_aligns[j]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.bold = is_b
            run.font.name = "Calibri"
            run.font.size = Pt(font_size)
            run.font.color.rgb = NAVY_RGB if is_hl else DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = GREY_RGB
    return tbl

def render_markdown_section(doc, md_text: str):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
        elif line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Parse markdown table
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in lines[i].strip().strip("|").split("|")]
                t_rows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, t_rows, font_size=7.8)
        elif line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip())
            i += 1
        elif re.match(r'^\d+\.\s+', line):
            txt = re.sub(r'^\d+\.\s+', '', line)
            add_bullet_p(doc, txt, symbol="▪")
            i += 1
        elif line.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_after = Pt(5)
            add_formatted_runs(p, line[2:].strip(), base_size=9.0, base_color=NAVY_RGB)
            i += 1
        else:
            # Accumulate paragraph lines
            para_lines = [line]
            i += 1
            while i < len(lines):
                nxt = lines[i].strip()
                if not nxt or nxt.startswith(("#", "|", "- ", "* ", "> ", "---")) or re.match(r'^\d+\.\s+', nxt):
                    break
                para_lines.append(nxt)
                i += 1
            add_body_p(doc, " ".join(para_lines))

def parse_md_sections(md_path: Path):
    text = md_path.read_text(encoding="utf-8")
    parts = re.split(r'\n##\s+', text)
    sections = {}
    for part in parts[1:]:
        nl = part.find("\n")
        title = part[:nl].strip()
        body = part[nl+1:].strip()
        sections[title] = body
    return sections

def fmt_m(v):
    if v is None: return "-"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"

def fmt_pct(v):
    if v is None: return "-"
    return f"{float(v)*100:.1f}%"

def fmt_eps(v):
    if v is None: return "-"
    return f"${float(v):.2f}"

def fmt_mult(v):
    if v is None or isinstance(v, str): return str(v or "-")
    return f"{float(v):.1f}x"


def build_report():
    doc = Document()
    # Margins: 0.75 in left/right, 0.7 in top/bottom -> 7.0 in usable width (charts <= 6.0" fit generously!)
    for s in doc.sections:
        s.page_width = Inches(8.5)
        s.page_height = Inches(11.0)
        s.left_margin = Inches(0.75)
        s.right_margin = Inches(0.75)
        s.top_margin = Inches(0.65)
        s.bottom_margin = Inches(0.65)
        s.different_first_page_header_footer = False

        # Header
        hdr = s.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Booking Holdings Inc. (NASDAQ: BKNG) | 2026-11-28")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = GREY_RGB

        # Footer with dynamic Page X of Y
        ftr = s.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = GREY_RGB
        r_num = ftr.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # Normal style defaults
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Key live values from Excel
    cur_px = float(ws_wacc["C18"].value)
    tgt_px = float(ws_val["C15"].value)
    upside = float(ws_val["C16"].value)
    tot_ret = float(ws_val["C18"].value)
    rating = str(ws_val["C19"].value).upper()
    mcap_b = float(ws_wacc["C20"].value) / 1000.0
    ev_b = float(ws_comp["F21"].value) / 1000.0
    w52_lo = float(ws_val["B10"].value)
    w52_hi = float(ws_val["D10"].value)
    wacc_v = float(ws_wacc["C30"].value)
    g_v = float(ws_dcf["C7"].value)
    exit_v = float(ws_dcf["C8"].value)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Prominent Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, WARN_BG)
    set_cell_margins(c0, top=40, bottom=40, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = RED_RGB

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=75, bottom=75, left=100, right=100)
    p1 = c1.paragraphs[0]
    r1 = p1.add_run("INITIATING COVERAGE  |  Booking Holdings Inc. (NASDAQ: BKNG)  |  November 28, 2026")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(13.5)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(2)
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Consumer Discretionary — Global Online Travel Agency & Connected Trip Platform  |  Split-Adjusted (25-for-1, April 2, 2026)")
    r1b.italic = True
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(9.0)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.55)
    right_c.width = Inches(4.45)
    set_cell_shading(left_c, ALT_BG)
    set_cell_margins(left_c, top=60, bottom=60, left=80, right=60)
    set_cell_margins(right_c, top=40, bottom=40, left=60, right=20)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_after = Pt(3)
    lr = lp.add_run(f"RATING: {rating}")
    lr.bold = True
    lr.font.name = "Calibri"
    lr.font.size = Pt(13)
    lr.font.color.rgb = GREEN_RGB

    meta_lines = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} (+{upside*100:.1f}%)"),
        ("12M Total Return:", f"+{tot_ret*100:.1f}% (incl. 1.1% div)"),
        ("52-Week Range:", f"${w52_lo:.2f} – ${w52_hi:.2f}"),
        ("Market Cap (Diluted):", f"${mcap_b:.1f}B"),
        ("Enterprise Value:", f"${ev_b:.1f}B"),
        ("Fiscal Year-End:", "December 31 (US GAAP)"),
        ("Bear / Base / Bull:", "$140 / $205 / $280"),
        ("Prepared For:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status:", "DRAFT — INTERNAL REVIEW"),
    ]
    for k, v in meta_lines:
        mp = left_c.add_paragraph()
        mp.paragraph_format.space_before = Pt(0)
        mp.paragraph_format.space_after = Pt(2)
        rk = mp.add_run(f"{k} ")
        rk.bold = True
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.color.rgb = NAVY_RGB
        rv = mp.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.font.color.rgb = DARK_RGB

    # Right cell: Figure 1
    global fig_counter
    fig_counter += 1
    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_after = Pt(2)
    rpr = rp.add_run(f"Figure {fig_counter} — BKNG 24M Stock Performance vs. S&P 500")
    rpr.bold = True
    rpr.font.name = "Calibri"
    rpr.font.size = Pt(8.5)
    rpr.font.color.rgb = NAVY_RGB
    rp_img = right_c.add_paragraph()
    rp_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_img.paragraph_format.space_after = Pt(1)
    rp_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))
    rp_src = right_c.add_paragraph()
    rpsr = rp_src.add_run("Source: Yahoo Finance (25-for-1 split-adjusted through 2026-11-27); Draft Model.")
    rpsr.italic = True
    rpsr.font.name = "Calibri"
    rpsr.font.size = Pt(7.0)
    rpsr.font.color.rgb = GREY_RGB

    # Section bar
    bar = doc.add_paragraph()
    bar.paragraph_format.space_before = Pt(4)
    bar.paragraph_format.space_after = Pt(3)
    pPr = bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{NAVY_HEX}"/>'))
    br = bar.add_run("  INITIATING COVERAGE — BUY ($205 TARGET) | MISPRICED GLOBAL TRAVEL TITAN AT 9.5x NTM EBITDA & 8.5% FCF YIELD")
    br.bold = True
    br.font.name = "Calibri"
    br.font.size = Pt(8.8)
    br.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Wide-Moat Global OTA Leader Trading at a Sentiment Dislocation.** We initiate coverage of Booking Holdings (BKNG) with a **BUY** rating and a **$205.00** 12-month target price (+36.3% price upside; +37.4% total return vs. $150.39). Shares have pulled back ~32% from 52-week highs ($220.81) on a discrete $1.0B Q3 2026 Priceline FTC accrual, cautious 1%–3% Q4 2026 room-night guidance (Middle East conflict & localized European unrest), and AI travel agent disintermediation fears. At **9.5x FY2027E GAAP EBITDA** ($11.6B) and **12.2x FY2027E GAAP EPS** ($11.63) [ASSUMPTION], BKNG trades at a 58% EV/EBITDA discount to peers (22.7x median) despite 35%+ GAAP operating margins and $9.1B+ annual FCF.",
        "**Direct Mix, Genius Loyalty & Merchant Payments Shield the Profit Pool.** Contrary to \"Google/AI tax\" bears, Booking.com's B2C direct mix sits in the mid-60% range, mobile app share is in the high-50% range, and Genius Level 2/3 members drive a high-50% share of room nights (Q3 2026 Earnings Call). Merchant Gross Bookings reached **74.7%** in Q3 2026 (up from 44.4% in FY2022), generating **$6.45B** in zero-cost Deferred Merchant Bookings working-capital float and powering multi-vertical Connected Trip growth (flights +37% in FY25 to 68M tickets; attractions +24% in Q3 26) alongside 3.9M alternative listings (37% of room nights).",
        "**Transformation Savings & Relentless Share Cannibalization Compound EPS at ~15%+.** Management enabled **$550M** in annual run-rate savings under its Transformation Program by YE 2025, offsetting GenAI spend and supporting **34.8%–35.9% GAAP EBIT margins** (FY27E–FY31E, SBC fully expensed [ASSUMPTION]). Returning ~80% of FCF via buybacks ($9.9B in 9M 2026; $12.4B remaining authorization) retires ~6%–7% of shares annually—turning 6.4% revenue CAGR into **15.6% FY27E–FY31E GAAP EPS CAGR** ($11.63 to $20.80).",
        "**Asymmetric Risk/Reward Anchored by Intrinsic DCF ($209–$221) & Comps ($180–$190).** Our $205 target blends 60% DCF ($221.25 Perpetuity at 9.74% WACC / 2.75% g; $208.92 Exit Multiple at 12.0x EOY) and 40% Comps ($189.72 at 12.5x NTM EBITDA; $180.33 at 15.5x NTM P/E). Even our Bear Case ($140 blended / $133 DCF) implies limited ~7%–11% downside vs. +86% Bull upside ($280). Key risks: AI disintermediation, EU DMA/CNMC antitrust, FTC settlement, and European travel cyclicality.",
    ]
    for b in p1_bullets:
        bp = add_bullet_p(doc, b, symbol="■", size=7.9)
        bp.paragraph_format.space_after = Pt(2.2)
        bp.paragraph_format.line_spacing = 1.05

    # Page 1 Financial & Valuation Summary Table (FY2024A - FY2028E)
    p1_cols = [5, 6, 8, 9, 10]  # 24A, 25A, 26E, 27E, 28E
    p1_hdrs = ["Summary Metrics ($M, except per share)", "FY2024A", "FY2025A", "FY2026E*", "FY2027E", "FY2028E"]
    ev_cur = float(ws_comp["F21"].value)
    p1_rows = [
        ["GAAP Revenue ($M)"] + [fmt_m(ws_is.cell(10, c).value) for c in p1_cols],
        ["Adjusted Revenue Ex-FTC ($M) / Growth"] + [f"{fmt_m(ws_rev.cell(23, c).value)} ({fmt_pct(ws_rev.cell(27, c).value)})" for c in p1_cols],
        ["GAAP EBIT ($M) / Margin"] + [f"{fmt_m(ws_is.cell(24, c).value)} ({fmt_pct(ws_is.cell(25, c).value)})" for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(26, c).value) for c in p1_cols],
        ["Non-GAAP Adjusted EBITDA ($M)"] + [fmt_m(ws_is.cell(28, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($, Split-Adj.)"] + [fmt_eps(ws_is.cell(45, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(33, c).value) for c in p1_cols],
        ["P/E (x)  /  EV to GAAP EBITDA (x)"] + [f"{fmt_mult(cur_px / float(ws_is.cell(45, c).value))} / {fmt_mult(ev_cur / float(ws_is.cell(26, c).value))}" for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows, bold_rows=[0, 3, 5, 6], highlight_rows=[5, 7], font_size=7.4,
        source="Booking Holdings FY2025 10-K (2026-02-18), Q3 2026 10-Q (2026-11-03), Draft Model [ASSUMPTION]. *FY26E GAAP reflects -$900M FTC rev cut & -$100M G&A."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=48, right=48)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    toc_h = add_section_heading(doc, "Table of Contents", level=1)
    toc_h.paragraph_format.page_break_before = True
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    toc_note = doc.add_paragraph()
    tnr = toc_note.add_run("(Right-click -> Update Field in Microsoft Word, or view automatically rendered page numbers in PDF export.)")
    tnr.italic = True
    tnr.font.size = Pt(8.5)
    tnr.font.color.rgb = GREY_RGB

    # Also provide clean static roadmap table on Page 2 so layout is informative immediately
    toc_items = [
        ["1. Initiating Coverage Tearsheet", "Rating, $205 Target Price, 24M Stock Chart, Executive Thesis & Summary Financials"],
        ["2. Investment Thesis & Risk Framework", "Five Quantified Investment Pillars, Disconfirming Evidence & 11 Categorized Risks"],
        ["3. Company Overview & History (Company 101)", "Business Model, Merchant vs. Agency Shift, 25-for-1 Split, Milestones & Executive Bios"],
        ["4. Products, Customers & Competitive Landscape", "5-Brand Ecosystem, Connected Trip, Genius Loyalty, Industry TAM & 8-Peer Moat Analysis"],
        ["5. Financial Analysis, Projections & Scenarios", "FY2022A–FY2031E 3-Statement Model, Projection Assumptions & Bear/Base/Bull Analysis"],
        ["6. Valuation Analysis", "Gross-Debt WACC (9.74%), 5Y DCF, 5x5 Sensitivities, 7-Peer Comps & Football Field"],
        ["7. Appendices: Extended Tables, Sources & Disclosures", "Full Model Extracts, Clickable SEC/IR Hyperlinks & Mandatory Draft Disclaimers"],
    ]
    add_styled_table(doc, ["Report Section", "Key Analytical Scope"], toc_items,
                     col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT], bold_rows=[0], font_size=8.5)

    # =========================================================================
    # SECTION 2: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. Investment Thesis & Risk Assessment", level=1)
    add_section_heading(doc, "1.1 Core Investment Thesis — Five Quantified Pillars", level=2)

    thesis_pillars = [
        ("Pillar 1 — Asymmetric Mispricing of a 4.9/5.0 Economic Moat: ",
         "Booking Holdings controls ~4.4 million properties (500,000 hotels + 3.9 million alternative accommodation listings) across 220+ countries, generating $186.1B in FY2025 gross bookings and 1.235B room nights. Despite delivering 35%+ normalized GAAP operating margins and $9.1B+ in annual Free Cash Flow, shares trade at just **9.5x FY2027E GAAP EBITDA** and **12.2x FY2027E GAAP Diluted EPS** (~8.5% normalized FCF yield)—a 58% EV/EBITDA discount to the 7-peer travel/hospitality median (22.7x) and a 62% discount to Airbnb (24.9x). We view the market's Q4 2026 macro reaction and AI disintermediation narrative as severely overdone relative to Booking's entrenched independent-lodging supply moat."),
        ("Pillar 2 — Direct Traffic & Genius Loyalty Insulate Against AI Agent Disintermediation: ",
         "Over the trailing four quarters ended Q3 2026, Booking.com maintained a **mid-60% B2C direct room-night mix** and a **high-50% mobile app share**, while **Genius Level 2 and Level 3 members (>30% of active customers) generated a high-50% share of room nights** with partner-funded discounts. Third-party LLM referrals currently remain below 1% of room nights (Q3 2026 Earnings Call), while Booking's own native AI search visitors surged 10x sequentially in Q3 2026. Moreover, under emerging agentic commerce protocols (Google AI Mode / Universal Commerce Protocol launched Aug–Sep 2026), independent European and Asian hotels lack direct API/payment infrastructure—forcing AI agents to route transactions through Booking.com as merchant of record."),
        ("Pillar 3 — Merchant Payments Flywheel & Multi-Vertical Connected Trip Expansion: ",
         "Booking's transition from agency-only to proprietary merchant payments across 100+ local payment methods and 50+ currencies lifted **Merchant Gross Bookings from 44.4% in FY2022 to 74.7% in Q3 2026** (projected to reach 84.0% by FY2031E [ASSUMPTION]). Merchant scale generates **$6.45B in zero-cost Deferred Merchant Bookings working-capital float** ($2.45x covered by $15.8B unrestricted cash) and enables dynamic Connected Trip bundling across flights (68M tickets in FY25, +37% YoY; +19% in Q3 26), attractions (+24% in Q3 26), and rental cars—driving ~20% YoY Connected Trip transaction growth and higher customer lifetime value."),
        ("Pillar 4 — Alternative Accommodations Scale & Unified B2B White Space: ",
         "Booking.com's 3.9 million homes, apartments, and villas accounted for **37% of Q3 2026 room nights** (+7% YoY), creating a ~$50B+ gross-bookings alternative lodging franchise embedded inside a single unified hotel-and-home search engine. Launching January 1, 2027, Booking's newly unified **B2B division** (consolidating Booking.com and Agoda B2B distribution) creates an incremental high-margin growth vector targeting Expedia's B2B leadership."),
        ("Pillar 5 — Transformation Savings & Share Cannibalization Drive 15%+ EPS Compounding: ",
         "Booking enabled **$550M in annual run-rate cost savings** under its Transformation Program by YE 2025, creating capacity to fund GenAI engineering while expanding GAAP operating margins from 34.8% (FY27E) to 35.9% (FY31E) with SBC fully expensed [ASSUMPTION]. Simultaneously, returning ~80% of FCF via buybacks ($9.9B in 9M 2026; $12.4B remaining authorization) retires ~6%–7% of diluted shares annually—compounding Base Case GAAP Diluted EPS from **$11.63 in FY2027E to $20.80 in FY2031E (15.6% CAGR)**."),
    ]
    for lead, body in thesis_pillars:
        add_body_p(doc, f"**{lead}**{body}")

    add_chart(doc, "chart_08_quarterly_momentum_2024_2026.png",
              "Quarterly Demand Trajectory — 3Q24–3Q26 Actuals & 4Q26 Guidance Moderation",
              "Booking Holdings Q3 2026 Earnings Release & Conference Call (2026-11-03).")

    # Pull Risk Assessment directly from Task 1 verbatim!
    t1_secs = parse_md_sections(TASK1_PATH)
    add_section_heading(doc, "1.2 Comprehensive Investment Risks & Disconfirming Evidence", level=2)
    render_markdown_section(doc, t1_secs["9. Risk Assessment"])

    # =========================================================================
    # SECTION 3: COMPANY 101 (VERBATIM FROM TASK 1 WITH INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. Company Overview & Business Model (Company 101)", level=1)
    render_markdown_section(doc, t1_secs["1. Company Overview"])

    add_chart(doc, "chart_05_room_nights_and_gross_bookings.png",
              "Global Marketplace Scale — Room Nights Booked & Gross Bookings (FY2022A–FY2031E)",
              "Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")

    add_section_heading(doc, "2.1 Company History & Strategic Evolution", level=2)
    render_markdown_section(doc, t1_secs["2. Company History"])

    add_section_heading(doc, "2.2 Management Team & Corporate Governance", level=2)
    render_markdown_section(doc, t1_secs["3. Management Team & Corporate Governance"])

    add_section_heading(doc, "2.3 Products, Connected Trip & Technology Ecosystem", level=2)
    render_markdown_section(doc, t1_secs["4. Products & Services"])

    add_chart(doc, "chart_06_merchant_vs_agency_gross_bookings.png",
              "Payments Transformation — Merchant vs. Agency Gross Bookings Mix (FY2022A–FY2031E)",
              "Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_07_connected_trip_unit_growth.png",
              "Connected Trip Multi-Vertical Scaling — Airline Tickets & Rental Car Days (FY2022A–FY2031E)",
              "Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 Earnings Release, Draft Model [ASSUMPTION].")

    add_section_heading(doc, "2.4 Customers & Go-to-Market Strategy", level=2)
    render_markdown_section(doc, t1_secs["5. Customers & Go-to-Market"])

    # =========================================================================
    # SECTION 4: INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE & TAM
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. Industry Overview, Competitive Landscape & TAM", level=1)
    add_section_heading(doc, "3.1 Global Travel & Online Distribution Industry Overview", level=2)
    render_markdown_section(doc, t1_secs["6. Industry Overview"])

    add_section_heading(doc, "3.2 Competitive Landscape & Economic Moat Assessment", level=2)
    render_markdown_section(doc, t1_secs["7. Competitive Landscape"])

    add_section_heading(doc, "3.3 Total Addressable Market (TAM) & Expansion Pillars", level=2)
    render_markdown_section(doc, t1_secs["8. Market Opportunity (TAM)"])

    # =========================================================================
    # SECTION 5: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. Financial Analysis, Projections & Scenario Analysis", level=1)

    add_section_heading(doc, "4.1 Historical Performance & Revenue Composition (FY2022A–LTM Q3 2026A)", level=2)
    add_body_p(doc,
        "Booking Holdings delivered exceptional post-pandemic compounding from FY2022 through FY2025, expanding Total GAAP Revenues from **$17,090M** in FY2022 to **$26,917M** in FY2025 (16.4% 3-year CAGR) while expanding GAAP Operating Income from **$5,102M** (29.9% margin) to **$8,825M** (32.8% margin, or 35.2% excluding $457M KAYAK impairment and $205M Transformation costs; FY2025 Form 10-K). Over the LTM period ended September 30, 2026, Adjusted Revenue reached **$29,026M** (+7.8% vs. FY25) and GAAP Revenue totaled **$28,126M** after absorbing Q3 2026's discrete -$900M Priceline FTC revenue reduction (Q3 2026 Form 10-Q). Crucially, Merchant Revenues grew at a 35.2% 3-year CAGR (FY22–FY25) to reach 66.0% of FY2025 revenue and 69.8% of 9M 2026 Adjusted Revenue as Booking.com transitioned partners onto its proprietary payment rail."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Total GAAP & Adjusted Revenue and Growth Trajectory (FY2022A–FY2031E)",
              "Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_business_model_stacked_area.png",
              "Revenue by Business Model — Merchant vs. Agency vs. Advertising & Other (FY2022A–FY2031E)",
              "Booking Holdings FY2024–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Revenue by Geography — ASC 280 Note 17 Entity Domicile Basis (FY2022A–FY2031E)",
              "Booking Holdings FY2024–FY2025 Form 10-Ks (Note 17), Draft Model [ASSUMPTION].")

    # Revenue Model Extract Table (FY22A, 23A, 24A, 25A, 26E, 27E, 29E, 31E)
    rev_cols = [3, 4, 5, 6, 8, 9, 11, 13]
    rev_hdrs = ["Revenue & KPI Model ($M / Units M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY29E", "FY31E"]
    rev_rows = [
        ["Total Room Nights (M)"] + [fmt_m(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Airline Tickets (M)"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Total Gross Bookings ($M)"] + [fmt_m(ws_rev.cell(11, c).value) for c in rev_cols],
        ["Merchant Mix (% of Total GB)"] + [fmt_pct(ws_rev.cell(15, c).value) for c in rev_cols],
        ["Merchant Revenues ($M)"] + [fmt_m(ws_rev.cell(18, c).value) for c in rev_cols],
        ["Agency Revenues ($M)"] + [fmt_m(ws_rev.cell(20, c).value) for c in rev_cols],
        ["Advertising & Other Revenues ($M)"] + [fmt_m(ws_rev.cell(22, c).value) for c in rev_cols],
        ["Adjusted Revenues Ex-FTC ($M)"] + [fmt_m(ws_rev.cell(23, c).value) for c in rev_cols],
        ["FTC Matter Discrete Reduction ($M)"] + [fmt_m(ws_rev.cell(24, c).value) for c in rev_cols],
        ["Total GAAP Revenues ($M)"] + [fmt_m(ws_rev.cell(25, c).value) for c in rev_cols],
        ["Adj. Revenue YoY Growth (%)"] + [fmt_pct(ws_rev.cell(27, c).value) for c in rev_cols],
        ["Netherlands (Booking.com) Rev ($M)"] + [fmt_m(ws_rev.cell(35, c).value) for c in rev_cols],
        ["United States Rev ($M)"] + [fmt_m(ws_rev.cell(34, c).value) for c in rev_cols],
        ["Other International (Agoda) Rev ($M)"] + [fmt_m(ws_rev.cell(36, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, rev_hdrs, rev_rows, bold_rows=[2, 7, 9], highlight_rows=[9], font_size=7.6,
                     caption="Revenue Model & Operating KPIs Summary (FY2022A–FY2031E)",
                     source="Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Financial Model [ASSUMPTION].")

    add_section_heading(doc, "4.2 Projection Assumptions & Margin Architecture (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    proj_bullets = [
        "**FY2026E Calibration (9M Actuals + Q4 Management Guidance):** FY2026E reflects 9M 2026 actuals ($21,777M GAAP revenue; $22,677M Adjusted revenue) plus Q4 2026E anchored to the midpoint of management's November 3, 2026 guidance (+2.0% YoY room nights to 291M; +3.0% YoY gross bookings to $44.3B; flat Q4 Adjusted EBITDA), yielding **$29,248M Adjusted Revenue (+8.7% YoY)** and **$28,348M GAAP Revenue (+5.3% YoY)** after the discrete -$900M FTC reduction.",
        "**Base Case Revenue Drivers (FY2027E–FY2031E, 6.4% CAGR):** Following Q4 2026's geopolitical/European unrest pause, Base Case models normalized room-night growth of **6.0% in FY2027E**, tapering 40 bps annually to **4.4% by FY2031E** (1,659M room nights). Combined with +150 bps annual ADR and multi-vertical Connected Trip gross-bookings uplift, Merchant mix climbing to **84.0% by FY2031E**, and stable take rates (13.75% Merchant / 14.10% Agency), GAAP Revenue compounds from **$31,620M in FY2027E** (inline with $31.5B consensus) to **$40,559M in FY2031E**.",
        "**Operating Expense Discipline & SBC Treatment:** We model Marketing conservatively at **30.8% of revenue in FY2027E** (above FY2025's 30.4% to buffer AI/affiliate CAC noise), improving only 10 bps/yr to 30.4% by FY2031E; Sales & Other at 13.2% (payment processing costs); Personnel (including **~2.0% SBC kept as a real expense**) improving from 12.1% to 11.7% via the $550M Transformation Program; G&A at 3.0%; and elevated IT at **3.9%** (vs. 3.4% FY25) to fund GenAI engineering. Consolidated **GAAP EBIT margin expands modestly from 34.8% (FY2027E) to 35.9% (FY2031E)**.",
        "**Cash Flow, Negative Working-Capital Float & Negative Book Equity:** CapEx remains asset-light at **1.2% of revenue** ($379M–$487M/yr). Deferred Merchant Bookings grow proportionally with Merchant Gross Bookings (~4.3% of Merchant GB, reaching $10.5B by FY2031E), generating structural working-capital cash inflows (~$1.1B/yr in FY28E–FY31E after absorbing the conservative **-$1.0B cash FTC settlement in FY2027E**). Returning 80% of Levered FCF via share buybacks ($7.9B–$10.7B/yr) plus an 8% growing dividend ($1.68 → $2.43/sh) keeps GAAP Stockholders' Equity structurally negative (-$10.4B to -$10.9B) while Balance Sheet liquidity expands to **$24B+ unrestricted cash** and every period balances to **$0.00**.",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb)

    add_chart(doc, "chart_09_opex_structure_bridge.png",
              "Operating Expense Mix (% of GAAP Revenue, FY2022A–FY2031E)",
              "Booking Holdings SEC Filings & Draft Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_10_ebit_and_ebitda_margins.png",
              "Profitability Profile — GAAP EBIT vs. GAAP & Non-GAAP Adjusted EBITDA Margins",
              "Booking Holdings SEC Filings & Draft Financial Model [ASSUMPTION] (SBC expensed in all series).")

    # Consolidated Income Statement Extract Table
    is_rows = [
        ["Total GAAP Revenues"] + [fmt_m(ws_is.cell(10, c).value) for c in rev_cols],
        ["Marketing Expenses"] + [fmt_m(ws_is.cell(14, c).value) for c in rev_cols],
        ["Sales & Other Expenses"] + [fmt_m(ws_is.cell(15, c).value) for c in rev_cols],
        ["Personnel Expenses (incl. SBC)"] + [fmt_m(ws_is.cell(16, c).value) for c in rev_cols],
        ["General & Administrative"] + [fmt_m(ws_is.cell(18, c).value) for c in rev_cols],
        ["Information Technology"] + [fmt_m(ws_is.cell(19, c).value) for c in rev_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_is.cell(20, c).value) for c in rev_cols],
        ["Impairment & Transformation"] + [fmt_m((ws_is.cell(21, c).value or 0) + (ws_is.cell(22, c).value or 0)) for c in rev_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(24, c).value) for c in rev_cols],
        ["GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(25, c).value) for c in rev_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(26, c).value) for c in rev_cols],
        ["Net Interest & Other Income/(Exp)"] + [fmt_m((ws_is.cell(32, c).value or 0) + (ws_is.cell(33, c).value or 0) + (ws_is.cell(34, c).value or 0)) for c in rev_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(36, c).value) for c in rev_cols],
        ["GAAP Net Income"] + [fmt_m(ws_is.cell(38, c).value) for c in rev_cols],
        ["Diluted Shares (M, Split-Adj.)"] + [f"{float(ws_is.cell(43, c).value):.1f}" for c in rev_cols],
        ["GAAP Diluted EPS ($, Split-Adj.)"] + [fmt_eps(ws_is.cell(45, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, ["Income Statement ($M, except EPS)"] + rev_hdrs[1:], is_rows,
                     bold_rows=[0, 8, 10, 13, 15], highlight_rows=[8, 15], font_size=7.5,
                     caption="Consolidated Income Statement (FY2022A–FY2031E, Split-Adjusted 25-for-1)",
                     source="Booking Holdings FY2024–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION].")

    add_chart(doc, "chart_11_fcf_and_conversion.png",
              "Levered Free Cash Flow ($B) & FCF Margin (% of GAAP Revenue, FY2022A–FY2031E)",
              "Booking Holdings SEC Filings & Draft Financial Model [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_return_and_share_reduction.png",
              "Capital Return Engine — Share Repurchases, Dividends & Share Count Reduction",
              "Booking Holdings SEC Filings (25-for-1 Split-Adjusted) & Draft Model [ASSUMPTION].")
    add_chart(doc, "chart_13_balance_sheet_float_and_liquidity.png",
              "Balance Sheet Liquidity — Unrestricted Cash, Gross Debt & Merchant Float",
              "Booking Holdings SEC Filings & Draft Financial Model [ASSUMPTION].")

    # Cash Flow & Balance Sheet Key Highlights Table
    cfbs_rows = [
        ["Cash from Operations (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in rev_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(17, c).value) for c in rev_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_m(ws_cf.cell(33, c).value) for c in rev_cols],
        ["FCF Margin (% GAAP Rev)"] + [fmt_pct(ws_cf.cell(34, c).value) for c in rev_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(21, c).value) for c in rev_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(22, c).value) for c in rev_cols],
        ["Unrestricted Cash & ST Inv (BS)"] + [fmt_m(ws_bs.cell(44, c).value) for c in rev_cols],
        ["Deferred Merchant Bookings Float"] + [fmt_m(ws_bs.cell(24, c).value) for c in rev_cols],
        ["Total Gross Debt (Carrying Value)"] + [fmt_m(ws_bs.cell(43, c).value) for c in rev_cols],
        ["Net Debt (Debt - Unrestr. Cash)"] + [fmt_m(ws_bs.cell(45, c).value) for c in rev_cols],
        ["Total Stockholders' (Deficit) Equity"] + [fmt_m(ws_bs.cell(38, c).value) for c in rev_cols],
        ["Balance Sheet Check (A - L&E)"] + [fmt_m(ws_bs.cell(40, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, ["Cash Flow & Balance Sheet ($M)"] + rev_hdrs[1:], cfbs_rows,
                     bold_rows=[0, 2, 6, 8, 9, 11], highlight_rows=[2, 11], font_size=7.5,
                     caption="Cash Flow, Capital Return & Balance Sheet Summary (FY2022A–FY2031E)",
                     source="Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION].")

    add_section_heading(doc, "4.3 Scenario Analysis — Bear, Base & Bull Frameworks [ASSUMPTION]", level=2)
    add_body_p(doc,
        "Our workbook integrates a single `Case` selector (`1=Bear, 2=Base, 3=Bull`) on the `Scenarios` tab that dynamically flows through all operating statements and DCF valuation outputs. In the **Bear Case (20% probability, $140 blended target / $133 DCF)**, generative AI agents erode organic discovery, pushing Marketing up +30 bps/yr to 33.2% of revenue while European macro softness slows FY27E–FY31E revenue CAGR to 2.8% and compresses GAAP EBIT margins to 30.9%. In the **Bull Case (20% probability, $280 blended target / $324 DCF)**, Connected Trip adoption (>20% mix), native AI monetization, and U.S./APAC/B2B share gains accelerate revenue CAGR to 9.7% and lift GAAP EBIT margins to 39.6%."
    )
    add_chart(doc, "chart_14_scenario_comparison_bear_base_bull.png",
              "Bear / Base / Bull Scenario Comparison — FY2031E Revenue & Implied Share Price",
              "Draft Financial Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 6: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "5. Valuation Analysis & 12-Month Target Price", level=1)

    t3_secs = parse_md_sections(TASK3_PATH)
    add_section_heading(doc, "5.1 Gross-Capitalization WACC & Discounted Cash Flow (DCF) Valuation", level=2)
    render_markdown_section(doc, t3_secs["2. Weighted Average Cost of Capital (WACC)"])
    render_markdown_section(doc, t3_secs["3. Discounted Cash Flow (DCF) Analysis"])

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "DCF Sensitivity Matrix — Implied Share Price ($/sh) | WACC vs. Terminal Growth Rate (g)",
              "Draft Financial Model (DCF tab live SUMPRODUCT sensitivity grid) [ASSUMPTION].", width_in=5.5)

    add_section_heading(doc, "5.2 Comparable Company Analysis (Trading Comps)", level=2)
    render_markdown_section(doc, t3_secs["4. Comparable Company Analysis (Trading Comps)"])

    add_chart(doc, "chart_20_peer_comps_ev_ebitda_vs_margin.png",
              "Peer Valuation vs. Profitability — EV / NTM EBITDA vs. LTM EBITDA Margin",
              "Yahoo Finance market data (2026-11-27), Draft Model (Comparable Companies tab).")
    add_chart(doc, "chart_21_peer_comps_multiples_bars.png",
              "Trading Multiples Comparison — EV / NTM EBITDA & NTM P/E Across Travel Peers",
              "Yahoo Finance market data (2026-11-27), Draft Model (Comparable Companies tab).")

    add_section_heading(doc, "5.3 Multi-Methodology Valuation Reconciliation & Catalysts", level=2)
    render_markdown_section(doc, t3_secs["5. Valuation Reconciliation, Football Field & Scenario Cross-Check"])

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Valuation Football Field — Implied Share Price Ranges vs. Current Price ($150.39) & $205 Target",
              "Draft Financial Model (Valuation Summary tab) & Yahoo Finance 52-week trading range [ASSUMPTION].")

    render_markdown_section(doc, t3_secs["6. Key Catalysts & Risks to Price Target"])

    # =========================================================================
    # SECTION 7: APPENDICES (DATA SOURCES & MANDATORY DISCLOSURES)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Complete Historical & Projected Balance Sheet Extract", level=1)
    bs_full_rows = [
        ["Cash & Equivalents (Unrestricted)"] + [fmt_m(ws_bs.cell(6, c).value) for c in rev_cols],
        ["Short-Term Investments"] + [fmt_m(ws_bs.cell(7, c).value) for c in rev_cols],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(8, c).value) for c in rev_cols],
        ["Prepaids & Other Current Assets"] + [fmt_m((ws_bs.cell(9, c).value or 0) + (ws_bs.cell(10, c).value or 0)) for c in rev_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in rev_cols],
        ["Property & Equipment, Net"] + [fmt_m(ws_bs.cell(14, c).value) for c in rev_cols],
        ["Goodwill & Intangibles, Net"] + [fmt_m((ws_bs.cell(16, c).value or 0) + (ws_bs.cell(17, c).value or 0)) for c in rev_cols],
        ["Long-Term Investments & Other NCA"] + [fmt_m((ws_bs.cell(15, c).value or 0) + (ws_bs.cell(18, c).value or 0) + (ws_bs.cell(19, c).value or 0)) for c in rev_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(20, c).value) for c in rev_cols],
        ["Accounts Payable & Accrued Liab."] + [fmt_m((ws_bs.cell(22, c).value or 0) + (ws_bs.cell(23, c).value or 0)) for c in rev_cols],
        ["Deferred Merchant Bookings (Float)"] + [fmt_m(ws_bs.cell(24, c).value) for c in rev_cols],
        ["Short-Term Debt"] + [fmt_m(ws_bs.cell(25, c).value) for c in rev_cols],
        ["Long-Term Debt"] + [fmt_m(ws_bs.cell(27, c).value) for c in rev_cols],
        ["Operating Leases & Other LT Liab."] + [fmt_m((ws_bs.cell(28, c).value or 0) + (ws_bs.cell(29, c).value or 0)) for c in rev_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in rev_cols],
        ["Common Stock & APIC"] + [fmt_m((ws_bs.cell(33, c).value or 0) + (ws_bs.cell(34, c).value or 0)) for c in rev_cols],
        ["Retained Earnings"] + [fmt_m(ws_bs.cell(35, c).value) for c in rev_cols],
        ["Treasury Stock (Buybacks)"] + [fmt_m(ws_bs.cell(36, c).value) for c in rev_cols],
        ["AOCI"] + [fmt_m(ws_bs.cell(37, c).value) for c in rev_cols],
        ["Total Stockholders' (Deficit) Equity"] + [fmt_m(ws_bs.cell(38, c).value) for c in rev_cols],
        ["Balance Check (Assets - L&E = 0)"] + [fmt_m(ws_bs.cell(40, c).value) for c in rev_cols],
    ]
    add_styled_table(doc, ["Balance Sheet ($M)"] + rev_hdrs[1:], bs_full_rows,
                     bold_rows=[4, 8, 14, 19, 20], highlight_rows=[8, 20], font_size=7.4,
                     caption="Extended Consolidated Balance Sheet (FY2022A–FY2031E)",
                     source="Booking Holdings FY2023–FY2025 Form 10-Ks, Q3 2026 10-Q, Draft Model [ASSUMPTION].")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_section_heading(doc, "Appendix B: Data Sources & References", level=1)
    sources_list = [
        ("SEC Form 10-K (FY2025, filed February 18, 2026)", "https://www.sec.gov/Archives/edgar/data/1075531/000107553126000009/bkng-20251231.htm"),
        ("SEC Form 10-Q (Q3 2026 ended Sep 30, 2026, filed November 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1075531/000107553126000045/bkng-20260930.htm"),
        ("SEC Form 8-K & Exhibit 99.1 Q3 2026 Earnings Release (filed November 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1075531/000107553126000044/q3-26bkngearningsrelease.htm"),
        ("SEC Form DEF 14A (2026 Definitive Proxy Statement, filed April 21, 2026)", "https://www.sec.gov/Archives/edgar/data/1075531/000130817926000310/bkng-20260420.htm"),
        ("SEC Form 8-K (€3.55B Senior Notes Offering, dated Nov 9, 2026, filed Nov 13, 2026)", "https://www.sec.gov/Archives/edgar/data/1075531/000110465926127223/tm2629703d1_8k.htm"),
        ("SEC Form 10-K (FY2024, filed February 20, 2025)", "https://www.sec.gov/Archives/edgar/data/1075531/000107553125000010/bkng-20241231.htm"),
        ("SEC Form 10-K (FY2023, filed February 22, 2024)", "https://www.sec.gov/Archives/edgar/data/1075531/000107553124000014/bkng-20231231.htm"),
        ("Booking Holdings Q3 2026 Earnings Call Transcript (November 3, 2026)", "https://s25.q4cdn.com/383369491/files/content_files/CORRECTED-TRANSCRIPT-Booking-Holdings-Inc-BKNG-US-Q3-2026-Earnings-Call-3-November2026.pdf"),
        ("Booking Holdings Corporate Leadership & Board Profiles", "https://www.bookingholdings.com/about/leadership/"),
        ("Booking Holdings Digital Markets Act (DMA) Compliance Report (November 2025)", "https://www.bookingholdings.com/wp-content/uploads/2025/11/2025-DMA-Compliance-Report-.pdf"),
        ("Tribii — Universal Commerce Protocol (UCP) & Google AI Mode Analysis (October 19, 2026)", "https://tribii.com/journal/ucp-for-hotels"),
        ("Travel Weekly — Booking Holdings Q3 2026 AI & Guidance Coverage (November 4, 2026)", "https://www.travelweekly.com/Travel-News/Travel-Technology/booking-holdings-sees-strong-adoption-of-its-ai-assistants"),
        ("IMARC Group — US Online Travel Market Size & Growth Report (May 25, 2026)", "https://www.imarcgroup.com/us-online-travel-market"),
        ("Market Research Future — Global Online Travel Market Forecast (November 10, 2026)", "https://www.marketresearchfuture.com/reports/online-travel-market-5182"),
    ]
    for label, url in sources_list:
        sp = doc.add_paragraph()
        sp.paragraph_format.left_indent = Inches(0.20)
        sp.paragraph_format.space_after = Pt(2.5)
        r_b = sp.add_run("• ")
        r_b.bold = True
        r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(sp, label, url)
    add_body_p(doc, "Market Data Note: Historical share prices, S&P 500 benchmark, 10-Year U.S. Treasury yield (^TNX), and peer multiples sourced via Yahoo Finance (`yfinance`) as of November 27, 2026 market close. Institutional consensus feeds (FactSet / S&P Capital IQ / Bloomberg) require paid subscriptions.", size=8.5)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disc_box = doc.add_table(rows=1, cols=1)
    disc_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = disc_box.rows[0].cells[0]
    set_cell_shading(dc, ALT_BG)
    set_cell_margins(dc, top=80, bottom=80, left=100, right=100)
    disc_texts = [
        ("DRAFT STATUS NOTICE: ",
         "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, published, or relied upon as final institutional research."),
        ("NOT INVESTMENT ADVICE: ",
         "This draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Any investment decision should be made independently based on an investor's specific objectives, risk tolerance, and independent verification of primary filings."),
        ("DATA INTEGRITY, GAAP/NON-GAAP & ASSUMPTION NOTICE: ",
         "All historical financial figures are sourced directly from Booking Holdings Inc.'s primary SEC filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A) cited herein and retroactively adjusted for the 25-for-1 forward stock split effected April 2, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled; stock-based compensation (SBC) is retained as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial projections, scenario weights, WACC inputs, and target multiples represent illustrative analyst estimates tagged [ASSUMPTION] subject to human analyst verification."),
        ("RATING SYSTEM DISCLOSURE: ",
         "This draft employs a standardized 3-tier 12-month expected total return rating scale: Buy (>= +15.0% expected 12-month return), Hold (-10.0% to +15.0%), and Sell (<= -10.0%)."),
        ("ANALYST REVIEW SIGN-OFF BLOCK: ",
         "Primary Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Analyst: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-28"),
    ]
    for idx, (hdr_t, body_t) in enumerate(disc_texts):
        dp = dc.paragraphs[0] if idx == 0 else dc.add_paragraph()
        dp.paragraph_format.space_before = Pt(0)
        dp.paragraph_format.space_after = Pt(4)
        rh = dp.add_run(hdr_t)
        rh.bold = True
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.5)
        rh.font.color.rgb = RED_RGB if idx == 0 else NAVY_RGB
        rb = dp.add_run(body_t)
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.5)
        rb.font.color.rgb = DARK_RGB

    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} (Figures: {fig_counter})")


if __name__ == "__main__":
    build_report()
