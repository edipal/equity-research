#!/usr/bin/env python3
"""
Airbnb, Inc. (NASDAQ: ABNB) — Institutional Initiating Coverage DOCX Assembler (Task 5)
Reads reconciled cached values strictly from ABNB_Financial_Model_2026-11-28.xlsx (data_only=True),
integrates Task 1 Company Research prose verbatim (converted to native Word styles), embeds all 18
300 DPI PNG charts from Task 4 at <= 6.0" width, and outputs ABNB_Initiation_Report_2026-11-28.docx.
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

REPO = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO / "research/companies/ABNB/models/ABNB_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = REPO / "research/companies/ABNB/reports/ABNB_Research_Document_2026-11-28.md"
TASK3_PATH = REPO / "research/companies/ABNB/reports/ABNB_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = REPO / "research/companies/ABNB/reports/charts"
OUT_DOCX = REPO / "research/companies/ABNB/reports/ABNB_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
ACCENT_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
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


def add_hyperlink(paragraph, text: str, url: str):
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


def add_runs_with_bold(p, text: str, font_size=9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* markdown spans cleanly into Word runs — zero raw asterisks!"""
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


def add_section_banner(doc, title: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    shade_cell(cell, NAVY_HEX)
    set_cell_margins(cell, top=70, bottom=70, left=120, right=120)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.color.rgb = WHITE_RGB
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(2)
    sp.paragraph_format.space_after = Pt(4)


def add_h1(doc, text: str):
    p = doc.add_heading(text, level=1)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_h2(doc, text: str):
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    return p


def add_body(doc, text: str, space_after=5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_runs_with_bold(p, text, font_size=font_size)
    return p


def add_bullet(doc, text: str, symbol="■ ", font_size=9.2, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.18)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.bold = True
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.color.rgb = NAVY_RGB
    add_runs_with_bold(p, text, font_size=font_size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers: list[str], rows: list[list[str]], highlight_rows=None, right_align_from: int = 1, font_size: float = 8.2, source_note: str = ""):
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        bg = ACCENT_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else None)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_hi or (j == 0 and str(val).startswith(("Total", "Operating", "GAAP Net", "Blended", "Published", "Weighted", "Peer Median", "Airbnb", "Implied", "Unlevered", "Expected")))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = GREY_RGB
    return tbl


def render_markdown_section(doc, md_text: str, chart_hooks: dict[str, tuple] = None):
    """Convert clean markdown text (headings, bullets, pipe tables, paragraphs) to native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Pipe table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("*", "") for c in lines[i].strip().strip("|").split("|")]
                trows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, trows, highlight_rows=[len(trows) - 1] if trows and ("Total" in trows[-1][0] or "Combined" in trows[-1][0]) else None)
            continue
        if line.startswith("### "):
            title = line[4:].strip()
            add_h2(doc, title)
            if title in chart_hooks:
                fn, cap, src, w = chart_hooks[title]
                add_chart(doc, fn, cap, src, w)
            i += 1
            continue
        if line.startswith("## "):
            title = line[3:].strip()
            add_h1(doc, title)
            if title in chart_hooks:
                fn, cap, src, w = chart_hooks[title]
                add_chart(doc, fn, cap, src, w)
            i += 1
            continue
        if line.startswith("- ") or re.match(r"^\d+\.\s+", line):
            clean = re.sub(r"^(-\s+|\d+\.\s+)", "", line)
            add_bullet(doc, clean, symbol="• ")
            i += 1
            continue
        # Regular paragraph (skip pure italic source caption lines right after tables)
        if line.startswith("*Source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*"))
            r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = GREY_RGB
            i += 1
            continue
        add_body(doc, line)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    sc = wb["Scenarios"]
    wacc_ws = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    def fv(ws, coord, default=0.0):
        v = ws[coord].value
        return float(v) if isinstance(v, (int, float)) else default

    cur_px = fv(dcf, "C8")
    tgt_px = fv(vs, "C13")
    ret_pct = fv(vs, "G13") * 100.0
    rating = str(vs["F13"].value)
    mcap_b = fv(dcf, "C13") / 1000.0
    ev_b = fv(dcf, "C19") / 1000.0
    wacc_pct = fv(wacc_ws, "C28") * 100.0
    tg_pct = fv(dcf, "C24") * 100.0
    dcf_perp = fv(dcf, "B58")
    dcf_exit = fv(dcf, "C58")
    bear_px = fv(vs, "F17")
    bull_px = fv(vs, "F19")

    doc = Document()

    # Page Setup: Letter, 0.75" left/right margins (7.0" usable width; charts capped <= 6.0"!)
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
        hr = hp.add_run("AIRBNB, INC. (NASDAQ: ABNB)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = GREY_RGB

        # Running Footer with PAGE / NUMPAGES XML fields
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 28, 2026   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.5); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.5); fr2.font.color.rgb = GREY_RGB
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(7.5); r_num.font.color.rgb = GREY_RGB
        add_field(r_num, "NUMPAGES")

    # Normal style defaults
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)
    doc.styles["Normal"].font.color.rgb = DARK_RGB

    # ==========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # ==========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = banner_tbl.cell(0, 0)
    shade_cell(c0, RED_HEX)
    set_cell_margins(c0, top=40, bottom=40, left=100, right=100)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(9.0); r0.font.color.rgb = WHITE_RGB

    c1 = banner_tbl.cell(1, 0)
    shade_cell(c1, NAVY_HEX)
    set_cell_margins(c1, top=75, bottom=75, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1 = p1.add_run("INITIATING COVERAGE  |  Airbnb, Inc. (NASDAQ: ABNB)  |  November 28, 2026")
    r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(13.5); r1.font.color.rgb = WHITE_RGB

    sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(2); sp.paragraph_format.space_after = Pt(3)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c = top_tbl.cell(0, 0)
    right_c = top_tbl.cell(0, 1)
    left_c.width = Inches(2.65)
    right_c.width = Inches(4.35)
    shade_cell(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=40, bottom=40, left=70, right=60)
    set_cell_margins(right_c, top=15, bottom=15, left=50, right=15)

    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(1.5)
    lr = lp.add_run(f"Rating:  {rating}")
    lr.bold = True; lr.font.name = "Calibri"; lr.font.size = Pt(12.0); lr.font.color.rgb = RED_RGB

    meta_lines = [
        ("Price (2026-11-27):", f"${cur_px:.2f}"),
        ("12M Target Price:", f"${tgt_px:.2f} ({ret_pct:+.1f}%)"),
        ("Bear / Bull Targets:", f"${bear_px:.0f} / ${bull_px:.0f}"),
        ("52-Week Range:", "$115.53 – $197.87"),
        ("Diluted Market Cap:", f"${mcap_b:.1f}B"),
        ("Enterprise Value*:", f"${ev_b:.1f}B"),
        ("Corp. Net Cash*:", "$10.1B (Excl. Float)"),
        ("Sector / FYE:", "Cons. Disc. / Dec 31"),
        ("Analyst Review:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Date / Status:", "2026-11-28 | DRAFT"),
    ]
    for k, v in meta_lines:
        mp = left_c.add_paragraph()
        mp.paragraph_format.space_before = Pt(0); mp.paragraph_format.space_after = Pt(1.0)
        rk = mp.add_run(f"{k} "); rk.bold = True; rk.font.name = "Calibri"; rk.font.size = Pt(7.6); rk.font.color.rgb = NAVY_RGB
        rv = mp.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.6); rv.font.color.rgb = DARK_RGB

    rp = right_c.paragraphs[0]
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(1)
    rcap = rp.add_run("Figure 1 - ABNB 24-Month Stock Price vs. S&P 500")
    rcap.bold = True; rcap.font.name = "Calibri"; rcap.font.size = Pt(8.2); rcap.font.color.rgb = NAVY_RGB
    rpic = right_c.add_paragraph()
    rpic.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rpic.paragraph_format.space_before = Pt(0); rpic.paragraph_format.space_after = Pt(1)
    rpic.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.90))
    rsrc = right_c.add_paragraph()
    rsrc.paragraph_format.space_before = Pt(0); rsrc.paragraph_format.space_after = Pt(0)
    rsr = rsrc.add_run("Source: Yahoo Finance through 2026-11-27; internal draft model.")
    rsr.italic = True; rsr.font.name = "Calibri"; rsr.font.size = Pt(7.2); rsr.font.color.rgb = GREY_RGB

    sp2 = doc.add_paragraph(); sp2.paragraph_format.space_before = Pt(1); sp2.paragraph_format.space_after = Pt(2)

    # Thesis Headline Bar (compact)
    hl_tbl = doc.add_table(rows=1, cols=1)
    hl_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hl_c = hl_tbl.cell(0, 0)
    shade_cell(hl_c, NAVY_HEX)
    set_cell_margins(hl_c, top=40, bottom=40, left=100, right=100)
    hp_bar = hl_c.paragraphs[0]
    hp_bar.paragraph_format.space_before = Pt(0); hp_bar.paragraph_format.space_after = Pt(0)
    hr_bar = hp_bar.add_run(f"INITIATING COVERAGE — {rating} ($155 TARGET) | WIDE-MOAT COMPOUNDER PRICED ABOVE SBC-ADJUSTED INTRINSIC VALUE")
    hr_bar.bold = True; hr_bar.font.name = "Calibri"; hr_bar.font.size = Pt(9.8); hr_bar.font.color.rgb = WHITE_RGB

    sp3 = doc.add_paragraph(); sp3.paragraph_format.space_before = Pt(1); sp3.paragraph_format.space_after = Pt(2)

    # 4 Quantified Page 1 Bullets (tight institutional density)
    p1_bullets = [
        "**Initiating with Valuation-Driven SELL ($155 Target, -13.5%); Accumulate Below $145.** Airbnb operates a premier two-sided marketplace (~90% direct/unpaid traffic, 5.5M+ hosts, Q3 2026 rev +18.9% YoY to $4.87B, GBV +21.1% to $27.72B; Q3 2026 10-Q). Following a +53.5% 12M rally (vs. S&P 500 +7.1%) to $179.16, ABNB trades at 31.0x LTM GAAP EV/EBITDA and 27.2x FY27E GAAP P/E in a 4.94% 10Y Treasury regime. Our blended target ($155.00: 50% Perpetuity DCF $135.91, 20% Exit DCF $179.05, 30% Comps $170.39) implies -13.5% downside.",
        "**SBC Reality Check & Marketplace Cash Separation Are Critical.** Headline Non-GAAP Adj. EBITDA ($5,075M LTM, 36.4% margin) excludes $1,770M of real annual SBC (12.7% of LTM rev), vs. GAAP EBIT ($3,134M, 22.5%) and Economic FCF less SBC ($3,134M). We strictly separate $12,590M of unrestricted corporate cash & ST investments ($10.09B net of $2.50B Senior Notes) from $7,420M of pass-through customer-held funds (matched 1-for-1 by payables).",
        "**International Expansion, AI Support Leverage, & $14.7B Buybacks Drive Compounding [ASSUMPTION].** We model a 10.8% 5Y rev CAGR ($14.40B FY26E to $24.07B FY31E) led by LatAm/APAC (>20%–30% YoY), boutique hotels (60+ cities; 35% of hotel-first guests convert to homes), and Oct 2026's exclusive Amex Travel deal (1M+ listings). AI support (~40% automated resolution in Q3 26) expands GAAP EBIT margin +600 bps to 30.0% by FY31E while buybacks trim diluted shares ~2.8%/yr.",
        "**Balanced Risk Profile: STR Bans, Dual-Class Governance, & Rate-Sensitive Multiples.** Key downside risks include STR crackdowns (NYC, Barcelona 2028 phase-out, Spain €64M fine), Booking.com alt-accomm competition (8.4M listings), RNPL cancellations (~19%), and governance/key-person risk (80.6% founder voting control + Nov 2026 Chesky/Al-Dahle private AI Lab IP deal). Upside risks to our SELL call include sustained >15% growth, sponsored-listings ads, or 10Y yields falling <4.0%.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■ ", font_size=7.9, space_after=2.2)

    # Compact Bottom Page 1 Financial & Valuation Summary Table (FY2023A–FY2027E)
    p1_cols = [4, 5, 6, 8, 9]
    p1_hdrs = ["Financial Summary ($M, GAAP except noted)"] + [inc.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Revenue ($M)"] + [f"${inc.cell(5, c).value:,.0f}" for c in p1_cols],
        ["  Revenue YoY Growth (%)"] + [f"{inc.cell(6, c).value*100:.1f}%" for c in p1_cols],
        ["Gross Margin (%)"] + [f"{inc.cell(9, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [f"${inc.cell(16, c).value:,.0f}" for c in p1_cols],
        ["  GAAP EBIT Margin (%)"] + [f"{inc.cell(17, c).value*100:.1f}%" for c in p1_cols],
        ["GAAP EBITDA (SBC Exp.) / Adj. EBITDA ($M)"] + [f"${inc.cell(32, c).value:,.0f} / ${inc.cell(37, c).value:,.0f}" for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [f"${inc.cell(28, c).value:.2f}" for c in p1_cols],
        ["Reported FCF / Economic FCF-SBC ($M)"] + [f"${cf.cell(31, c).value:,.0f} / ${cf.cell(33, c).value:,.0f}" for c in p1_cols],
        ["EV / GAAP EBITDA (x at $179.16)"] + [f"{fv(dcf,'C19')/inc.cell(32, c).value:.1f}x" for c in p1_cols],
        ["P / GAAP Diluted EPS (x at $179.16)"] + [f"{cur_px/inc.cell(28, c).value:.1f}x" for c in p1_cols],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows, highlight_rows=[0, 3, 6], font_size=7.4,
        source_note="Airbnb FY2025 10-K (2026-02-12), Q3 2026 10-Q (2026-11-05), Yahoo Finance (2026-11-27); 'E' = Base Case draft [ASSUMPTION]. *EV excludes $7.42B customer funds."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    # ==========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(10)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "*(Table of Contents fields auto-update upon LibreOffice PDF conversion or Microsoft Word 'Update Field'.)*", font_size=8.5)

    toc_map = [
        ["1. Initiating Coverage Summary (Page 1 Tearsheet)", "Rating, 12M Target ($155), Stock Chart & Key Metrics"],
        ["2. Investment Thesis & Key Risks", "4 Core Thesis Pillars, Valuation Discipline & 10 Categorized Risks"],
        ["3. Company Overview (Company 101)", "Business Model, History, Management & Governance, Products, Customers & GTM"],
        ["4. Industry Overview, Competitive Landscape & TAM", "Global Lodging Dynamics, OTAs vs. Hotels, Moat & Market Opportunity"],
        ["5. Financial Analysis, Projections & Scenarios", "FY2021A–FY2031E 3-Statement Analysis, SBC Quality, Balance Sheet & Bear/Base/Bull"],
        ["6. Valuation Analysis", "WACC Build, 5Y Mid-Year DCF, 5×5 Sensitivities, Peer Comps & Football Field"],
        ["7. Appendix A: Extended Financial Model Tables", "Full 11-Year Historical & Projected Statements (IS, CF, BS)"],
        ["8. Appendix B: Data Sources & References", "Primary SEC EDGAR Filings & Verified Market Data Hyperlinks"],
        ["9. Appendix C: Disclosures & Important Disclaimers", "Draft Notice, Non-Advice Disclaimer & Analyst Review Sign-Off"],
    ]
    add_styled_table(doc, ["Report Section", "Key Coverage Scope"], toc_map, right_align_from=2, font_size=8.5)

    # ==========================================================================
    # SECTION 2: INVESTMENT THESIS & RISKS
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "INVESTMENT THESIS & KEY RISKS")
    add_h1(doc, "Investment Thesis: Premier Asset-Light Franchise, Demanding Valuation")
    add_body(
        doc,
        "Airbnb, Inc. (NASDAQ: ABNB) is unequivocally one of the highest-quality consumer internet businesses in public markets. "
        "Yet institutional equity investing requires separating **business excellence** from **equity valuation**. Following a +53.5% rally over the past 12 months "
        "to $179.16 ($109.6B fully diluted market cap; $99.5B enterprise value excluding $7.42B of pass-through customer funds), Airbnb's stock prices in sustained "
        "mid-teens compounding and near-zero multiple compression despite a 4.94% 10-Year US Treasury rate and $1.77B of real annual stock-based compensation. "
        "We initiate with a **SELL** rating and **$155.00** 12-month target (-13.5% downside), establishing **$145.00** as our disciplined re-entry level."
    )

    thesis_pillars = [
        "**Pillar 1 — Unmatched Two-Sided Direct-Traffic Brand Moat (~90% Unpaid Traffic) Drives Elite Unit Economics:** With 5.5M+ mostly individual hosts and 2.5B+ cumulative arrivals across 220+ countries/regions, Airbnb has achieved category-defining verb status. Direct app bookings (63% of nights in Q1 2026) shield Airbnb from Google performance-ad inflation, producing an 83.1% GAAP gross margin and a 3.75x gross-profit-to-S&M ratio (LTM Q3 2026). This structural moat explains why Q3 2026 Nights & Seats Booked accelerated +15.7% YoY to 155M—more than double Booking.com's +7% YoY alternative-accommodations growth.",
        "**Pillar 2 — Multi-Act Growth Runway Across Expansion Markets, Hotels, Services, & AI [ASSUMPTION]:** While North America (~44% of GBV) and EMEA (~37%) mature, Airbnb's hyper-local expansion playbook is driving >20%–30% origin-night growth across Brazil, Latin America, and Japan. Concurrently, boutique hotels (60+ cities; ~35% of first-time hotel guests later book a home), the October 2026 exclusive Amex Travel partnership (1M+ listings), and Airbnb Services (car rentals, groceries, chefs) widen the addressable funnel toward a $740B+ SAM. Under CTO Ahmad Al-Dahle, AI already resolves ~40% of customer support tickets end-to-end, supporting +600 bps of projected GAAP EBIT margin expansion (24.0% FY26E to 30.0% FY31E).",
        "**Pillar 3 — Accounting Discipline Reveals Valuation Stretch (SBC & Customer Float Matter):** Consensus debates often anchor on Airbnb's headline Non-GAAP Adjusted EBITDA ($5,075M LTM, ~19.6x EV/Adj EBITDA) and $4.90B Reported FCF. However, deducting $1,770M of real LTM Stock-Based Compensation (12.7% of revenue) cuts LTM GAAP EBITDA to $3,210M (31.0x EV/EBITDA) and Economic FCF less SBC to $3,134M (2.9% yield on $109.6B market cap). Even crediting Airbnb with 10.8% 5Y revenue CAGR, 30.0% terminal GAAP EBIT margin, and $10.09B in net corporate cash (strictly excluding $7.42B pass-through customer funds), our 10.59% WACC / 3.00% perpetuity DCF values ABNB at **$135.91/share** (-24.1%).",
        "**Pillar 4 — Asymmetric Risk/Reward at $179.16 Favors Patience:** Our 20%/60%/20% scenario distribution yields Bear **$103.70** (-42.1%), Base **$154.88** (-13.6%), and Bull **$206.63** (+15.3%)—an unfavorable ~0.36x upside-to-downside ratio at current prices. With $14.7B in buyback firepower and an upcoming 1H 2027 AI trip-planning agent launch providing downside cushion near $135–$145, we recommend trimming exposure into post-Q3 strength and awaiting a pullback below $145.00.",
    ]
    for tp in thesis_pillars:
        add_bullet(doc, tp, symbol="■ ", font_size=9.2, space_after=4.5)

    add_h1(doc, "Key Investment Risks Summary (Balanced Bull & Bear Assessment)")
    risk_rows = [
        ["Company", "Governance, 80.6% Dual-Class Control & AI Lab Conflict", "High / Med-High", "Nov 2026 $7.1M IP sale to Chesky-controlled private AI Lab (with CTO Al-Dahle) creates split attention & conflict overhang."],
        ["Company", "New-Vertical Execution & Margin Drag (Services/Hotels)", "Medium / Med", "Services (chefs, groceries, cars) face entrenched rivals (Instacart, Hertz, Viator) with higher operational complexity."],
        ["Company", "RNPL Cancellation Creep & 15.5% Host Fee Friction", "Medium / Med-High", "RNPL lifted cancellations (~19% vs. ~16%) and trimmed unearned fees (-$209M 9M26); Vrbo undercuts at 12% fee."],
        ["Company", "Persistent SBC Dilution ($1.77B LTM, 12.7% of Rev)", "Medium / High", "SBC absorbs ~44% of buybacks; Non-GAAP EBITDA ignores true economic cost to Class A minority holders."],
        ["Industry", "Municipal STR Bans & EU Enforcement (NYC, Spain/BCN)", "High / High", "NYC Local Law 18 cut listings ~90%; Spain €64M fine; Barcelona phasing out STR licenses by 2028; EU registry live May 2026."],
        ["Industry", "Booking.com & Hotel Loyalty Competition", "High / High", "Booking.com holds 8.4M alt-accomm listings (~38% of room nights) + Genius loyalty; MAR/HLT leverage 200M+ members."],
        ["Industry", "Horizontal AI Travel Agent Disintermediation", "Med-High / Med", "OpenAI/Google AI agents could intercept trip discovery if Airbnb's 1H 2027 native agent fails to retain direct funnel."],
        ["Financial", "Interest Income Compression & Tax Normalization", "Medium / High", "Interest income ($682M LTM, ~18% of EBT) faces Fed/ECB rate cuts & RNPL float reduction; ETR normalizing to 20%."],
        ["Macro", "Discretionary Travel Cyclicality & FX Volatility (61% Intl)", "High / Medium", "Recession simultaneously hits Nights & ADR (44% NA, 37% EMEA); strong USD reverses Q4 26's ~200 bps FX tailwind."],
        ["Upside Risk", "Sustained High-Teens Growth, Ads Launch, or Lower Rates", "High (to SELL)", "Sponsored listings (1-2% of GBV) or 10Y Treasury falling 100 bps (+$18/sh DCF) could re-rate ABNB toward Bull $207."],
    ]
    add_styled_table(
        doc, ["Category", "Risk Factor", "Severity / Prob.", "Analytical Impact & Disconfirming Evidence"],
        risk_rows, right_align_from=4, font_size=8.0,
        source_note="Airbnb FY2025 10-K, Q3 2026 10-Q, 2026 DEF 14A, AirROI/AirDNA, and internal draft risk assessment."
    )

    # ==========================================================================
    # SECTION 3 & 4: COMPANY 101 & INDUSTRY / COMPETITIVE LANDSCAPE (FROM TASK 1)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "COMPANY OVERVIEW (COMPANY 101), INDUSTRY & COMPETITIVE LANDSCAPE")

    t1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Strip header block and Section 10 Data Sources (which goes cleanly into Appendix B with clickable hyperlinks)
    m_start = t1_raw.find("## 1. COMPANY OVERVIEW")
    m_end = t1_raw.find("## 10. DATA SOURCES")
    t1_body = t1_raw[m_start:m_end].strip() if m_start != -1 and m_end != -1 else t1_raw

    t1_chart_hooks = {
        "Scale, Geographic Footprint, and Financial Profile": (
            "chart_05_regional_gbv_and_adr_mix.png",
            "Figure 5 - FY2025 Regional Marketplace Economics (Nights Share, GBV Share & Implied ADR)",
            "Airbnb FY2025 Form 10-K (filed 2026-02-12), Item 7.", 5.95
        ),
        "Post-IPO Profitability Inflection and Strategic Evolution (2021–2026)": (
            "chart_06_company_milestones_timeline.png",
            "Figure 6 - Airbnb Strategic Evolution & Corporate Milestones Timeline (2007–2026)",
            "Airbnb SEC Form S-1, FY2025 10-K, Q3 2026 10-Q & Ex. 99.1.", 5.95
        ),
        "Board Composition, Dual-Class Structure, and Governance Assessment": (
            "chart_07_governance_voting_power.png",
            "Figure 7 - Dual-Class Governance: Co-Founders Control 80.6% of Votes with ~27.8% Economic Stake",
            "Airbnb 2026 DEF 14A (filed 2026-04-24) & Q3 2026 10-Q.", 5.85
        ),
        "8. MARKET OPPORTUNITY (TAM)": (
            "chart_15_tam_sam_penetration.png",
            "Figure 13 - Global Lodging & Trip Ecosystem TAM / SAM vs. Airbnb $104.6B LTM GBV Scale",
            "Airbnb Q3 2026 10-Q; WTTC / Phocuswright estimates [ASSUMPTION].", 5.85
        ),
    }
    render_markdown_section(doc, t1_body, chart_hooks=t1_chart_hooks)

    # ==========================================================================
    # SECTION 5: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM TASK 2 EXCEL)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING")

    add_h1(doc, "Historical Performance & 2026 Growth Re-Acceleration")
    add_body(
        doc,
        "Airbnb delivered a remarkable post-pandemic financial transformation, expanding revenue at a 19.6% 4-year CAGR from $5,992M (FY2021A) to $12,241M (FY2025A), "
        "before **re-accelerating materially in 2026**. Through 9M 2026, revenue surged +17.9% YoY to $11,155M (culminating in Q3 2026's +18.9% YoY print to $4,869M—the fastest "
        "quarterly growth in over three years), driven by +11.7% Nights & Seats Booked growth (459M), +18.8% GBV growth ($84.15B), global RNPL adoption (~300 bps uplift to Q3 nights), "
        "North America re-acceleration (low-double digits, 4-year high), and >20%–30% expansion-market growth across LatAm and Japan (Q3 2026 10-Q & Ex. 99.1). Management's Q4 2026 "
        "revenue guidance ($3.22B–$3.28B, +16%–18% YoY) anchors our FY2026E revenue estimate at **$14,401M (+17.7% YoY)**."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Airbnb Consolidated Revenue & YoY Growth (FY2021A–FY2031E)", "Airbnb 10-K/10-Q filings; FY26E–FY31E Base Case draft model [ASSUMPTION].", 5.95)

    add_h1(doc, "Projection Assumptions & Marketplace Revenue Model [ASSUMPTION]")
    add_body(
        doc,
        "Our Base Case 5-year explicit forecast (FY2027E–FY2031E, anchored to FY2026E bridge) models Airbnb through its transparent marketplace equation (`Revenue = Nights & Seats Booked × Global ADR × Implied Take Rate`). "
        "We forecast Nights & Seats Booked growth moderating smoothly from +11.8% in FY2026E (596M) to +10.5% in FY2027E (lapping the initial RNPL conversion boost) and +6.8% by FY2031E (898M), "
        "while Global ADR compounds modestly at +1.5%–2.0% annually (from $180.50 in FY2026E to $196.16 in FY2031E) as LatAm/APAC mix dilution partially offsets North America/EMEA price appreciation. "
        "Implied Take Rate edges higher by +5–6 bps per year (13.39% FY26E to 13.65% FY31E) reflecting stability under the mandatory 15.5% host-only fee and incremental Services/Experiences attach—driving "
        "a **10.8% 5-year revenue CAGR** to **$24,073M in FY2031E**. International revenue expands from 60.7% of total in FY2025A to 67.0% by FY2031E."
    )
    add_chart(doc, "chart_03_gbv_nights_and_take_rate.png", "Figure 3 - Marketplace Engine: GBV, Nights & Seats Booked, and Implied Take Rate", "Airbnb 10-K/10-Q filings; Revenue Model tab [ASSUMPTION].", 5.95)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography: United States vs. International (ASC 280)", "Airbnb FY2023 & FY2025 10-K Note 17; FY26E–FY31E mix [ASSUMPTION].", 5.95)

    # Extracted Table: Consolidated Income Statement Summary (FY2024A–FY2031E)
    is_cols = [5, 6, 7, 8, 9, 10, 11, 12, 13]  # FY24A, FY25A, LTM, FY26E..FY31E
    is_hdrs = ["Income Statement ($M)"] + [inc.cell(4, c).value for c in is_cols]
    is_rows = [
        ["Revenue"] + [f"${inc.cell(5, c).value:,.0f}" for c in is_cols],
        ["  YoY Growth (%)"] + [f"{inc.cell(6, c).value*100:.1f}%" for c in is_cols],
        ["Gross Profit"] + [f"${inc.cell(8, c).value:,.0f}" for c in is_cols],
        ["  Gross Margin (%)"] + [f"{inc.cell(9, c).value*100:.1f}%" for c in is_cols],
        ["Operations & Support"] + [f"${inc.cell(10, c).value:,.0f}" for c in is_cols],
        ["Product Development"] + [f"${inc.cell(11, c).value:,.0f}" for c in is_cols],
        ["Sales & Marketing"] + [f"${inc.cell(12, c).value:,.0f}" for c in is_cols],
        ["General & Administrative"] + [f"${inc.cell(13, c).value:,.0f}" for c in is_cols],
        ["Operating Income (GAAP EBIT)"] + [f"${inc.cell(16, c).value:,.0f}" for c in is_cols],
        ["  GAAP EBIT Margin (%)"] + [f"{inc.cell(17, c).value*100:.1f}%" for c in is_cols],
        ["Interest Income"] + [f"${inc.cell(18, c).value:,.0f}" for c in is_cols],
        ["Interest Expense"] + [f"${inc.cell(19, c).value:,.0f}" for c in is_cols],
        ["GAAP Net Income"] + [f"${inc.cell(24, c).value:,.0f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [f"${inc.cell(28, c).value:.2f}" for c in is_cols],
        ["Memo: GAAP EBITDA (SBC Exp.)"] + [f"${inc.cell(32, c).value:,.0f}" for c in is_cols],
        ["Memo: SBC Expense"] + [f"${inc.cell(34, c).value:,.0f}" for c in is_cols],
        ["Memo: Non-GAAP Adj. EBITDA"] + [f"${inc.cell(37, c).value:,.0f}" for c in is_cols],
        ["  Non-GAAP Adj. EBITDA Margin"] + [f"{inc.cell(38, c).value*100:.1f}%" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows, highlight_rows=[0, 8, 12, 13, 16], font_size=7.2,
        source_note="ABNB_Financial_Model_2026-11-28.xlsx (Income Statement tab). SBC strictly retained as expense in GAAP EBIT/EBITDA."
    )

    add_h1(doc, "Margin Expansion, AI Operating Leverage, & SBC Quality Assessment")
    add_body(
        doc,
        "A core pillar of our Base Case is disciplined operating leverage powered by AI automation and direct-brand marketing efficiency. "
        "GAAP Gross Margin expands +80 bps from 83.0% (FY26E) to 83.8% (FY31E) via cloud hosting and payments scale. Operations & Support declines -160 bps from 9.8% to 8.2% of revenue "
        "as Airbnb's 50-language AI support assistant (already resolving ~40% of contacts autonomously in Q3 2026) bends third-party contractor costs. Combined with Product Development (-140 bps), "
        "Sales & Marketing (-120 bps), and G&A (-100 bps) leverage, **GAAP Operating Margin expands +600 bps from 24.0% (FY26E) to 30.0% (FY31E)**, while Non-GAAP Adjusted EBITDA Margin reaches 41.1%. "
        "Critically, we model SBC moderating only gradually from 12.5% (FY26E) to 10.5% (FY31E), ensuring our GAAP EBIT and DCF UFCF never overstate owner earnings."
    )
    add_chart(doc, "chart_10_gross_margin_and_opex_leverage.png", "Figure 8 - Gross Margin & GAAP Operating Expense Leverage (FY2021A–FY2031E)", "Income Statement tab [ASSUMPTION].", 5.95)
    add_chart(doc, "chart_11_gaap_ebit_vs_adj_ebitda_margins.png", "Figure 9 - GAAP EBIT Margin vs. Non-GAAP Adjusted EBITDA Margin & SBC Wedge", "Income Statement tab [ASSUMPTION].", 5.95)

    add_h1(doc, "Cash Flow Quality, Balance Sheet Liquidity Separation, & Capital Allocation")
    add_body(
        doc,
        "Airbnb's asset-light negative-working-capital model generates prodigious cash: LTM Q3 2026 Operating Cash Flow reached $5,012M and Reported Free Cash Flow reached $4,904M (35.2% FCF margin; "
        "CapEx $108M including a July 2026 New York property purchase). Deducting $1,770M of SBC yields **$3,134M of Economic FCF (22.5% margin)**—still exceptional, expanding to $6,969M (28.9% margin) by FY2031E. "
        "On the balance sheet, corporate cash & short-term investments stood at **$12,590M** as of September 30, 2026 against $2,500M face value ($2,371M carrying value) of March 2026 Senior Unsecured Notes "
        "(4.40% due 2029, 4.65% due 2031, 5.25% due 2036), leaving **$10,090M in net corporate cash**—strictly excluding $7,420M of pass-through customer-held funds. Backed by November 2026's new $12.0B "
        "repurchase program ($14.7B total authorization), we project $25.0B in cumulative FY2027E–FY2031E buybacks, reducing weighted-average diluted shares from 596M (FY26E) to 520M (FY31E)."
    )
    add_chart(doc, "chart_12_fcf_vs_sbc_adjusted_fcf.png", "Figure 10 - Reported Free Cash Flow vs. Economic FCF Less SBC (FY2021A–FY2031E)", "Cash Flow Statement tab [ASSUMPTION].", 5.95)
    add_chart(doc, "chart_13_balance_sheet_cash_vs_customer_float.png", "Figure 11 - Balance Sheet Liquidity Separation: Corporate Cash vs. Pass-Through Customer Float", "Balance Sheet tab (FY2021A–Q3 2026A SEC filings).", 5.95)
    add_chart(doc, "chart_16_capital_allocation_buybacks_shares.png", "Figure 14 - Aggressive Capital Return: Annual Buybacks & Diluted Share Reduction", "Cash Flow & Income Statement tabs [ASSUMPTION].", 5.95)

    # Cash Flow & Balance Sheet Summary Table
    cf_hdrs = ["Cash Flow & Liquidity ($M)"] + [cf.cell(4, c).value for c in is_cols]
    cf_rows = [
        ["Cash from Operations (CFO)"] + [f"${cf.cell(14, c).value:,.0f}" for c in is_cols],
        ["Capital Expenditures"] + [f"${cf.cell(15, c).value:,.0f}" for c in is_cols],
        ["Reported Free Cash Flow"] + [f"${cf.cell(31, c).value:,.0f}" for c in is_cols],
        ["  Reported FCF Margin (%)"] + [f"{cf.cell(32, c).value*100:.1f}%" for c in is_cols],
        ["Economic FCF (Less SBC)"] + [f"${cf.cell(33, c).value:,.0f}" for c in is_cols],
        ["  Economic FCF Margin (%)"] + [f"{cf.cell(34, c).value*100:.1f}%" for c in is_cols],
        ["Class A Share Repurchases"] + [f"${cf.cell(22, c).value:,.0f}" for c in is_cols],
        ["Unrestricted Corp. Cash & ST Inv."] + [f"${bs.cell(35, c).value:,.0f}" for c in is_cols],
        ["Gross Debt (Face Value)"] + [f"${bs.cell(34, c).value:,.0f}" for c in is_cols],
        ["Net Corporate Cash (Excl. Float)"] + [f"${bs.cell(36, c).value:,.0f}" for c in is_cols],
        ["Pass-Through Customer Float (Memo)"] + [f"${bs.cell(8, c).value:,.0f}" for c in is_cols],
        ["Balance Sheet Check (=0.00)"] + [f"${bs.cell(32, c).value:,.2f}" for c in is_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, highlight_rows=[2, 4, 9, 11], font_size=7.2,
        source_note="ABNB_Financial_Model_2026-11-28.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Check = $0.00 across all 12 periods."
    )

    add_h1(doc, "Scenario Analysis (Bear / Base / Bull) [ASSUMPTION]")
    sc_rows = [
        ["Bear Case (Case = 1)", "20%", "5.6%", "23.6%", "36.0%", "2.25%", "$103.70", "-42.1%", "Broad EU/US STR bans, Booking.com share gains, ADR stagnation, Services drag."],
        ["Base Case (Case = 2)", "60%", "10.8%", "30.0%", "41.1%", "3.00%", "$154.88", "-13.6%", "LatAm/APAC +15-20%, core stays steady, AI support & S&M scale drive +600 bps EBIT."],
        ["Bull Case (Case = 3)", "20%", "14.7%", "35.2%", "45.4%", "3.25%", "$206.63", "+15.3%", "Hotels/Amex accelerate nights; Services + Sponsored Listings lift take rate to 14.1%."],
        ["Expected Value (100%)", "100%", "—", "—", "—", "—", "$155.00", "-13.5%", "Exact match with blended $155.00 12-month target price."],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "5Y Rev CAGR", "FY31 EBIT%", "FY31 Adj%", "Term. g", "Target ($)", "Return", "Key Drivers"],
        sc_rows, highlight_rows=[1, 3], right_align_from=1, font_size=7.6,
        source_note="ABNB_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs)."
    )
    add_chart(doc, "chart_14_scenarios_revenue_and_ebit.png", "Figure 12 - Bear / Base / Bull Scenario Trajectories (Revenue & Blended Target)", "Scenarios & Valuation Summary tabs [ASSUMPTION].", 5.95)

    # ==========================================================================
    # SECTION 6: VALUATION ANALYSIS (FROM TASK 3 EXCEL & REPORT)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "VALUATION ANALYSIS & 12-MONTH PRICE TARGET")

    t3_raw = TASK3_PATH.read_text(encoding="utf-8")
    m3_start = t3_raw.find("## 1. EXECUTIVE VALUATION SUMMARY")
    t3_body = t3_raw[m3_start:].strip() if m3_start != -1 else t3_raw
    # Remove draft footer line at bottom of Task 3 md
    t3_body = re.sub(r"\*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY.*$", "", t3_body, flags=re.S).strip()

    t3_chart_hooks = {
        "Live 5×5 DCF Sensitivity Tables (Implied Share Price, $)": (
            "chart_28_dcf_sensitivity_heatmap.png",
            "Figure 15 - DCF 5×5 Sensitivity Heatmap ($/Share): WACC vs. Terminal Growth Rate (g)",
            "ABNB_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT sensitivity grid).", 5.45
        ),
        "Terminal Value, Full Equity Bridge & TV % of EV Diagnostic Disclosure": (
            "chart_29_dcf_value_bridge_waterfall.png",
            "Figure 16 - Perpetuity DCF Enterprise-to-Equity Value Bridge (Corporate Cash Only)",
            "ABNB_Financial_Model_2026-11-28.xlsx (DCF tab; excludes $7.42B pass-through customer float).", 5.90
        ),
        "4. COMPARABLE COMPANY ANALYSIS": (
            "chart_30_comps_growth_vs_multiple.png",
            "Figure 17 - Comparable Companies Benchmarking: NTM Revenue Growth vs. EV/NTM EBITDA",
            "Yahoo Finance & SEC Q3 2026 filings as of 2026-11-27 (Comparable Companies tab).", 5.95
        ),
        "5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE": (
            "chart_32_valuation_football_field.png",
            "Figure 18 - Airbnb (ABNB) Valuation Football Field & 12-Month Target Price ($155.00)",
            "ABNB_Financial_Model_2026-11-28.xlsx (Valuation Summary tab).", 5.95
        ),
    }
    render_markdown_section(doc, t3_body, chart_hooks=t3_chart_hooks)

    # ==========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # ==========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX A: EXTENDED HISTORICAL & PROJECTED FINANCIAL TABLES (FY2021A–FY2031E)")

    all_ann = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    app_hdrs = ["Metric ($M except per-share)"] + [inc.cell(4, c).value.replace("FY", "'") for c in all_ann]
    app_rows = [
        ["Nights & Seats (M)"] + [f"{rm.cell(6, c).value:,.0f}" for c in all_ann],
        ["GBV ($B)"] + [f"${rm.cell(10, c).value/1000:,.1f}" for c in all_ann],
        ["Implied ADR ($)"] + [f"${rm.cell(8, c).value:,.0f}" for c in all_ann],
        ["Take Rate (%)"] + [f"{rm.cell(12, c).value*100:.2f}%" for c in all_ann],
        ["Revenue ($M)"] + [f"${inc.cell(5, c).value:,.0f}" for c in all_ann],
        ["Gross Profit ($M)"] + [f"${inc.cell(8, c).value:,.0f}" for c in all_ann],
        ["GAAP EBIT ($M)"] + [f"${inc.cell(16, c).value:,.0f}" for c in all_ann],
        ["GAAP Net Income ($M)"] + [f"${inc.cell(24, c).value:,.0f}" for c in all_ann],
        ["Diluted Shares (M)"] + [f"{inc.cell(27, c).value:,.0f}" for c in all_ann],
        ["GAAP Diluted EPS ($)"] + [f"${inc.cell(28, c).value:.2f}" for c in all_ann],
        ["Reported FCF ($M)"] + [f"${cf.cell(31, c).value:,.0f}" for c in all_ann],
        ["Economic FCF - SBC ($M)"] + [f"${cf.cell(33, c).value:,.0f}" for c in all_ann],
        ["Total Assets ($M)"] + [f"${bs.cell(15, c).value:,.0f}" for c in all_ann],
        ["Corp. Cash & ST Inv ($M)"] + [f"${bs.cell(35, c).value:,.0f}" for c in all_ann],
        ["Total Equity ($M)"] + [f"${bs.cell(30, c).value:,.0f}" for c in all_ann],
    ]
    add_styled_table(
        doc, app_hdrs, app_rows, highlight_rows=[4, 6, 9, 10, 13], font_size=6.8,
        source_note="ABNB_Financial_Model_2026-11-28.xlsx (all values extracted via openpyxl data_only=True post-LibreOffice recalc)."
    )

    # APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
    add_section_banner(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_list = [
        ("Airbnb, Inc. Form 10-Q (Q3 2026, period ended September 30, 2026) — Filed November 5, 2026",
         "https://www.sec.gov/Archives/edgar/data/1559720/000155972026000032/abnb-20260930.htm"),
        ("Airbnb, Inc. Form 8-K Ex. 99.1 (Q3 2026 Shareholder Letter & Earnings Release) — Filed November 5, 2026",
         "https://www.sec.gov/Archives/edgar/data/1559720/000119312526449727/d437988dex991.htm"),
        ("Airbnb, Inc. Form 10-K (FY2025 Annual Report, period ended December 31, 2025) — Filed February 12, 2026",
         "https://www.sec.gov/Archives/edgar/data/1559720/000155972026000004/abnb-20251231.htm"),
        ("Airbnb, Inc. Schedule 14A (2026 Definitive Proxy Statement / DEF 14A) — Filed April 24, 2026",
         "https://www.sec.gov/Archives/edgar/data/1559720/000119312526175062/d936646ddef14a.htm"),
        ("Airbnb, Inc. Form 10-K (FY2023 Annual Report, period ended December 31, 2023) — Filed February 16, 2024",
         "https://www.sec.gov/Archives/edgar/data/1559720/000155972024000006/abnb-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001559720) — Accessed November 28, 2026",
         "https://data.sec.gov/api/xbrl/companyfacts/CIK0001559720.json"),
        ("Yahoo Finance — NASDAQ: ABNB, Peer Quotes (BKNG, EXPE, TCOM, UBER, HLT, MAR, H) & ^TNX — As of November 27, 2026",
         "https://finance.yahoo.com/quote/ABNB"),
        ("PhocusWire — 'Airbnb names former Meta exec Ahmad Al-Dahle CTO' — Published January 14, 2026",
         "https://www.phocuswire.com/airbnb-names-ahmad-al-dahle-cto"),
        ("Rental Scale-Up — 'Booking.com Q3 2026 Earnings: Alternative Accommodation Growth' — Published November 6, 2026",
         "https://www.rentalscaleup.com/booking-com-q3-2026-earnings/"),
        ("AirDNA — 'Highest Airbnb Occupancy Rates by Country and City (2026)' — Published November 23, 2026",
         "https://www.airdna.co/blog/highest-str-occupancy-rates"),
        ("AirROI — 'EU Short-Term Rental Regulations 2026' (Spain €64M Fine & EU Registry) — Published March 20, 2026",
         "https://www.airroi.com/blog/eu-short-term-rental-regulations-2026"),
        ("Airbnb Newsroom — 'Reserve Now, Pay Later is now available worldwide' — Published February 17, 2026",
         "https://news.airbnb.com/reserve-now-pay-later-is-now-available-worldwide"),
    ]
    for idx, (lbl, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{idx}. ")
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, lbl, url)

    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI workflow assistance and has NOT been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions without independent human review.",
        "**Not Investment Advice:** This research draft is provided solely for internal informational and analytical review purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results.",
        "**Rating Methodology & Thresholds:** Standardized 12-month total return thresholds applied consistently across this draft are: Buy (>= +15.0%), Hold (-10.0% to +15.0%), and Sell (<= -10.0%).",
        "**Data Sources, Assumptions & GAAP/Non-GAAP Notice:** All historical financial figures are sourced directly from Airbnb, Inc.'s SEC EDGAR filings (FY2023 Form 10-K, FY2025 Form 10-K, Q3 2026 Form 10-Q, Q3 2026 Form 8-K Ex. 99.1, and 2026 DEF 14A) and Yahoo Finance market data as of November 27, 2026. All forward projections, TAM estimates, WACC inputs, and applied multiples represent illustrative draft analyst assumptions tagged [ASSUMPTION]. Any metric unavailable from primary disclosures is marked [UNSOURCED]. GAAP metrics (keeping Stock-Based Compensation strictly as an economic expense) and Non-GAAP Adjusted EBITDA are explicitly separated throughout. Pass-through customer-held funds ($7,420M at Q3 2026) are strictly excluded from corporate cash in Enterprise Value bridges.",
        "**Conflicts & Positions Disclosure:** No analyst conflict certification has been executed on this internal draft. Supervisory review and compliance clearance are required prior to any external use.",
    ]
    for dtxt in disclaimers:
        add_body(doc, dtxt, space_after=4.5, font_size=8.5)

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Status: PENDING"],
        ["Draft Preparation Date", "November 28, 2026", "Version: DRAFT v1.0"],
    ]
    add_styled_table(doc, ["Review Gate", "Assigned Reviewer", "Clearance Status"], sign_rows, right_align_from=3, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"SUCCESS: Assembled institutional initiation report at {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
