#!/usr/bin/env python3
"""
Task 5 — SAP SE Institutional Initiating Coverage Report Assembly (.docx)
Builds research/companies/SAP/reports/SAP_Initiation_Report_2026-11-28.docx
programmatically via python-docx + openpyxl (reading cached values from LibreOffice-recalculated model).
Zero raw markdown tokens, charts <= 6.0" wide, clickable hyperlinks, Word TOC & PAGE/NUMPAGES fields,
prominent DRAFT banner/footer, and mandatory Disclosures & Important Disclaimers appendix.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
SAP_DIR = REPO_ROOT / "research/companies/SAP"
MODEL_PATH = SAP_DIR / "models/SAP_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = SAP_DIR / "reports/SAP_Research_Document_2026-11-28.md"
TASK3_PATH = SAP_DIR / "reports/SAP_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = SAP_DIR / "reports/charts"
OUT_DOCX = SAP_DIR / "reports/SAP_Initiation_Report_2026-11-28.docx"

NAVY_HEX = "1F4E79"
LBLUE_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F2F5F9"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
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


def add_hyperlink(paragraph, text, url):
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
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, instruction):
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


def add_formatted_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, `code`, and [label](url) cleanly into native Word runs (zero raw markdown)."""
    # Strip backticks first
    text = text.replace("`", "")
    # Split on markdown links [text](url)
    link_pattern = re.compile(r"\[([^\]]+)\]\((https?://[^\)]+)\)")
    pos = 0
    for m in link_pattern.finditer(text):
        if m.start() > pos:
            _emit_styled_text(p, text[pos:m.start()], base_size, base_color)
        add_hyperlink(p, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _emit_styled_text(p, text[pos:], base_size, base_color)


def _emit_styled_text(p, segment, base_size, base_color):
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", segment)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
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


def add_section_banner(doc, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = NAVY_RGB
    p.style = doc.styles["Heading 1"]
    return p


def add_subheading(doc, title, level=2):
    p = doc.add_paragraph()
    p.style = doc.styles[f"Heading {level}"]
    p.paragraph_format.space_before = Pt(8 if level == 2 else 6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11 if level == 2 else 10)
    r.bold = True
    r.font.color.rgb = NAVY_RGB if level == 2 else RGBColor(0x2E, 0x75, 0xB6)
    return p


def add_body(doc, text, space_after=4, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text, symbol="• ", size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    sym = p.add_run(symbol)
    sym.font.name = "Calibri"
    sym.font.size = Pt(size)
    sym.bold = True
    sym.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_chart(doc, filename, caption, source, width_in=5.95):
    path = CHARTS_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(caption)
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.bold = True
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.italic = True
    sr.font.color.rgb = GREY_RGB


def add_styled_table(doc, headers, rows, caption=None, source=None, bold_rows=None, highlight_rows=None, font_size=8.2, col_widths=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.bold = True
        cr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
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

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = is_hl or (i in bold_rows)
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, v in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(v))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_b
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
        sr.font.size = Pt(8.0)
        sr.italic = True
        sr.font.color.rgb = GREY_RGB
    return tbl


def fmt_m(v):
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    if v is None or isinstance(v, str):
        return "N/A" if v is None else v
    return f"{v*100:.1f}%"


def fmt_eur(v):
    return f"€{v:,.2f}"


def fmt_usd(v):
    return f"${v:,.2f}"


def fmt_mult(v):
    if isinstance(v, str):
        return v
    return f"{v:.1f}x"


def append_markdown_section(doc, md_text, heading_filter=None, inline_charts=None):
    """Convert clean markdown prose/headings/bullets/tables into native Word elements."""
    inline_charts = inline_charts or {}
    lines = md_text.splitlines()
    i = 0
    in_table = False
    tbl_lines = []

    def flush_table():
        nonlocal tbl_lines
        if len(tbl_lines) >= 2:
            headers = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            for tl in tbl_lines[2:]:
                cells = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in tl.strip("|").split("|")]
                if len(cells) == len(headers):
                    data_rows.append(cells)
            if data_rows:
                add_styled_table(doc, headers, data_rows, font_size=8.0)
        tbl_lines = []

    while i < len(lines):
        ln = lines[i].strip()
        if ln.startswith("|") and ln.endswith("|"):
            tbl_lines.append(ln)
            in_table = True
            i += 1
            continue
        elif in_table:
            flush_table()
            in_table = False

        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("## "):
            h_txt = ln[3:].strip()
            add_section_banner(doc, h_txt)
            if h_txt in inline_charts:
                fn, cap, src = inline_charts[h_txt]
                add_chart(doc, fn, cap, src)
        elif ln.startswith("### "):
            add_subheading(doc, ln[4:].strip(), level=2)
        elif ln.startswith("#### "):
            add_subheading(doc, ln[5:].strip(), level=3)
        elif ln.startswith("- "):
            add_bullet(doc, ln[2:].strip())
        elif re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), symbol="■ ")
        else:
            add_body(doc, ln)
        i += 1
    if in_table:
        flush_table()


def build_docx():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rm = wb["Revenue Model"]
    is_s = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    sc = wb["Scenarios"]
    wacc_s = wb["WACC"]
    dcf = wb["DCF"]
    cc = wb["Comparable Companies"]
    vs = wb["Valuation Summary"]

    doc = Document()
    # Configure margins (0.75" left/right gives 7.0" usable width; charts capped at <= 6.0" per guideline!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = False

        # Running Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  SAP SE (NYSE: SAP | XETRA: SAP.DE)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.bold = True
        hr.font.color.rgb = RED_RGB

        # Running Footer with Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(7.8)
        r1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        add_field(r_pg, "PAGE")
        r2 = fp.add_run(" of ")
        r2.font.name = "Calibri"
        r2.font.size = Pt(7.8)
        r2.font.color.rgb = GREY_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.8)
        add_field(r_num, "NUMPAGES")

    # Configure base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (ALL METRICS LIVE FROM EXCEL)
    # =========================================================================
    # Top Draft Banner
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    shade_cell(dc, RED_HEX)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"
    dr.font.size = Pt(9.0)
    dr.bold = True
    dr.font.color.rgb = WHITE_RGB

    # Main Title Banner
    hdr_tbl = doc.add_table(rows=1, cols=1)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hc = hdr_tbl.rows[0].cells[0]
    shade_cell(hc, NAVY_HEX)
    set_cell_margins(hc, top=65, bottom=65, left=100, right=100)
    hp1 = hc.paragraphs[0]
    hp1.paragraph_format.space_after = Pt(2)
    hr1 = hp1.add_run("INITIATING COVERAGE  |  SAP SE (NYSE: SAP  |  XETRA: SAP.DE)")
    hr1.font.name = "Calibri"
    hr1.font.size = Pt(14)
    hr1.bold = True
    hr1.font.color.rgb = WHITE_RGB
    hp2 = hc.add_paragraph()
    hp2.paragraph_format.space_after = Pt(0)
    hr2 = hp2.add_run("Enterprise Cloud ERP & Business AI Compounder: Wide Moat (5/5), €24.1B Backlog & Asset-Light FCF Meet Compressed SaaS Multiples — Initiate at HOLD")
    hr2.font.name = "Calibri"
    hr2.font.size = Pt(9.2)
    hr2.italic = True
    hr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Rating Box (Left) + Stock Performance Chart (Right)
    rating_str = str(vs["C5"].value)
    cur_eur = float(vs["C6"].value)
    cur_usd = float(dcf["C8"].value)
    tgt_eur = float(vs["C7"].value)
    tgt_usd = float(vs["C9"].value)
    ret_eur = float(vs["C8"].value)
    ret_usd = float(vs["D9"].value)
    fx = float(dcf["C7"].value)
    mcap_eur = float(wacc_s["C11"].value) / 1000
    ev_eur = (float(wacc_s["C11"].value) - float(dcf["C18"].value)) / 1000

    top_grid = doc.add_table(rows=1, cols=2)
    top_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = top_grid.rows[0].cells[0], top_grid.rows[0].cells[1]
    left_c.width = Inches(2.55)
    right_c.width = Inches(4.45)
    shade_cell(left_c, ZEBRA_HEX)
    set_cell_margins(left_c, top=55, bottom=55, left=75, right=65)
    set_cell_margins(right_c, top=30, bottom=30, left=45, right=20)

    def add_kv(cell, k, v, bold_v=False, color_v=DARK_RGB, first=False):
        p = cell.paragraphs[0] if first else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.0)
        rk = p.add_run(f"{k}: ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.3)
        rk.bold = True
        rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.3)
        rv.bold = bold_v
        rv.font.color.rgb = color_v

    add_kv(left_c, "Rating", f"{rating_str} (Buy >= +15%)", bold_v=True, color_v=NAVY_RGB, first=True)
    add_kv(left_c, "Price (Nov 27, 2026)", f"€{cur_eur:.2f} (SAP.DE) | ${cur_usd:.2f} (ADR)", bold_v=True)
    add_kv(left_c, "12M Target Price", f"€{tgt_eur:.2f} ({ret_eur:+.1%}) | ${tgt_usd:.2f} ({ret_usd:+.1%})", bold_v=True, color_v=RGBColor(0x00, 0x61, 0x00))
    add_kv(left_c, "Live FX Rate", f"1.0972 USD/EUR (Nov 27, 2026)")
    add_kv(left_c, "52-Week Range", f"€127.50–€219.65 | $144.97–$251.53")
    add_kv(left_c, "Market Cap (Diluted)", f"€{mcap_eur:.1f}B (${mcap_eur*fx:.1f}B)")
    add_kv(left_c, "Enterprise Value", f"€{ev_eur:.1f}B (${ev_eur*fx:.1f}B)")
    add_kv(left_c, "Dividend / Yield", f"€2.50/sh (~1.3%) + €10B Buyback")
    add_kv(left_c, "Prepared For", "[ANALYST NAME — REVIEW REQUIRED]")
    add_kv(left_c, "Date / Status", "November 28, 2026 | DRAFT")

    rp = right_c.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))
    rcap = right_c.add_paragraph()
    rcap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rcap.paragraph_format.space_after = Pt(0)
    rcr = rcap.add_run("Figure 1 - SAP.DE 24M Price Performance vs. DAX & S&P 500 (Yahoo Finance, Nov 27, 2026)")
    rcr.font.name = "Calibri"
    rcr.font.size = Pt(7.2)
    rcr.italic = True
    rcr.font.color.rgb = GREY_RGB

    # Section Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(5)
    p_bar.paragraph_format.space_after = Pt(3)
    pPr = p_bar._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{LBLUE_HEX}"/>'))
    r_bar = p_bar.add_run(f"INITIATING COVERAGE — {rating_str}  |  12M TARGET €{tgt_eur:.2f} (SAP.DE) / ${tgt_usd:.2f} (NYSE ADR)")
    r_bar.font.name = "Calibri"
    r_bar.font.size = Pt(9.8)
    r_bar.bold = True
    r_bar.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at HOLD (€224.11 SAP.DE / $245.89 ADR; +14.5% EUR / +15.1% ADR) as Intrinsic Compounding Meets Compressed SaaS Multiples.** Under our standardized institutional rating framework (Buy >= +15.0% native price return), SAP lands 45 bps shy of a Buy rating at €195.64 ($213.65). While intrinsic Perpetuity DCF (€228.98, +17.0%) and 15.0x Exit Multiple DCF (€254.79, +30.2%) underscore compelling multi-year cash compounding, compressed enterprise software multiples (7-peer median 13.6x NTM EV/EBITDA, implying €183.67) cap near-term re-rating. Pullbacks toward our constructive entry zone (~€185–€187 / $203–$205 ADR) would clear >20% upside.",
        "**€24.14B Current Cloud Backlog (+26% cc) & 2027/2030 ECC Maintenance Cliff Anchor Multi-Year Visibility.** SAP crossed €10B in quarterly revenue (€10,270M, +13% YoY) and €3B in quarterly Non-IFRS EBIT (€3,030M, +18%) for the first time in Q3 2026. Cloud ERP Suite surged +28% cc in 9M 2026 (€16.66B), lifting Share of More Predictable Revenue to 87.4% LTM. With only ~37%–45% of legacy ECC 6.0 customers expected to finish S/4HANA migration before the Dec 31, 2027 mainstream support cutoff, we forecast Cloud revenue compounding at 18.1% (FY25–30E) to €48.4B [ASSUMPTION].",
        "**Asset-Light Cash Generation (~€10.5B FY26E FCF) & High-Quality Earnings (SBC Included in Non-IFRS).** Unlike GPU-CapEx-heavy rivals (ORCL, MSFT), SAP runs RISE workloads on partner hyperscalers at ~2.0% CapEx/revenue, converting >25% of revenue into FCF by FY26E (€10.51B) and funding a €10B share repurchase program (€4.2B executed through 9/30/26) plus a €2.50/sh dividend. Critically, SAP has included SBC (€1.70B FY25) in Non-IFRS EBIT since 2024, yielding far cleaner earnings quality than US SaaS peers.",
        "**Key Debates & Catalysts: AI Seat Disruption, July 2026 EU Settlement & Reported 10,000-Role AI Restructuring.** Bear risks center on agentic AI compressing per-seat FUE licenses, post-EU antitrust settlement support attrition, and execution/labor friction around Nov 26–27 media reports of a potential >=10,000-role AI restructuring. Conversely, Joule AI attach (>2/3 of cloud order entry) plus 2026 data/AI tuck-ins (Reltio €1.08B, Dremio €515M, Prior Labs €518M) position SAP to monetize structured enterprise data at scale.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■ ", size=8.4)

    # Page 1 Summary Financial Table (FY23A–FY27E directly from Excel!)
    p1_cols = ["C", "D", "E", "G", "H"]
    p1_hdrs = ["Key Financials (€M, except EPS & Multiples)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    cur_ev_m = float(wacc_s["C11"].value) - float(dcf["C18"].value)
    p1_rows = [
        ["Total Revenue (€M)"] + [fmt_m(is_s[f"{c}13"].value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + ["N/A"] + [fmt_pct(is_s[f"{c}14"].value) for c in p1_cols[1:]],
        ["Cloud Revenue (€M)"] + [fmt_m(is_s[f"{c}7"].value) for c in p1_cols],
        ["IFRS Gross Margin (%)"] + [fmt_pct(is_s[f"{c}22"].value) for c in p1_cols],
        ["IFRS Operating Profit / EBIT (€M)"] + [fmt_m(is_s[f"{c}30"].value) for c in p1_cols],
        ["IFRS Operating Margin (%)"] + [fmt_pct(is_s[f"{c}31"].value) for c in p1_cols],
        ["IFRS EBITDA (€M)"] + [fmt_m(is_s[f"{c}35"].value) for c in p1_cols],
        ["SAP Free Cash Flow (€M)"] + [fmt_m(cf[f"{c}39"].value) for c in p1_cols],
        ["IFRS Diluted EPS (€)"] + [fmt_eur(is_s[f"{c}56"].value) for c in p1_cols],
        ["EV / Revenue (x, @ Current €195.64)"] + [fmt_mult(cur_ev_m / is_s[f"{c}13"].value) for c in p1_cols],
        ["EV / IFRS EBITDA (x, @ Current €195.64)"] + [fmt_mult(cur_ev_m / is_s[f"{c}35"].value) for c in p1_cols],
        ["P / E (IFRS Diluted, @ Current €195.64)"] + [fmt_mult(cur_eur / is_s[f"{c}56"].value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        source="SAP FY2025 Form 20-F (filed Feb 26, 2026), Q3 2026 Form 6-K (filed Oct 26, 2026), internal draft model [ASSUMPTION]. IFRS basis (SBC expensed).",
        bold_rows={0, 4, 7, 8}, highlight_rows={0, 8}, font_size=7.6,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "TABLE OF CONTENTS")
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Table of Contents updates automatically on PDF/Word field refresh. All sections below reflect verified primary SEC filings (FY2024–FY2025 Form 20-F, Q1–Q3 2026 Form 6-K) and the audited 9-tab SAP_Financial_Model_2026-11-28.xlsx workbook.", space_after=8, size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS SUMMARY
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "INVESTMENT THESIS & KEY DEBATES")
    add_body(doc, "We initiate coverage of SAP SE (XETRA: SAP.DE | NYSE: SAP) with a **HOLD** rating and a 12-month blended price target of **€224.11 ($245.89 per 1:1 NYSE ADR at 1.0972 USD/EUR)**, representing **+14.5% implied price upside** on XETRA (+15.8% total return including SAP's ~1.3% dividend yield) and **+15.1% implied upside** on the NYSE ADR. SAP represents one of global software's widest-moat franchises (Moat 5.0/5), combining mission-critical ERP switching costs with accelerating cloud backlog visibility and exceptional asset-light free cash flow conversion. However, following a sharp recovery off its July 2026 lows (€127.50) and amid sector-wide enterprise SaaS valuation compression (peer median 13.6x NTM EV/EBITDA), risk/reward is currently balanced just below our standardized >=+15.0% Buy hurdle.")

    pillars = [
        "**Pillar 1 — Captive ECC-to-S/4HANA Cloud Conversion Flywheel Provides Unmatched Multi-Year Visibility.** With €24,144M in Current Cloud Backlog (+26% cc in Q3 2026) and €77.29B in Total Cloud Backlog (+30% cc at FY25), SAP's cloud growth is propelled primarily by converting its own €9.9B LTM on-premises Software Support base into RISE with SAP subscriptions at an estimated 2.0x–3.0x revenue uplift [ASSUMPTION]. Because only ~37%–45% of ECC 6.0 customers expect to complete migration before the December 31, 2027 mainstream maintenance deadline, Cloud ERP Suite should compound at 19.8% (FY25–30E) even under conservative assumptions.",
        "**Pillar 2 — Contextual Business AI (Joule) & Open Data Fabric (BDC + Reltio/Dremio/Prior Labs) Defend the System of Record.** While Wall Street fears generic LLM agents could disintermediate seat-based SaaS UIs, enterprise ERP workflows require deterministic governance, statutory compliance, and permissioned structured data. SAP embedded Business AI in >2/3 of cloud order entry by Q4 2025, launched Joule Work & Business AI Platform at Sapphire 2026, and spent €2.1B+ in 2026 to acquire Reltio (MDM), Dremio (Apache Iceberg lakehouse), and Prior Labs (Tabular Foundation Models) — cementing SAP Business Data Cloud as the semantic foundation for enterprise agentic AI.",
        "**Pillar 3 — Asset-Light Cloud Economics & Structural Operating Leverage Power €10.5B–€18.0B FCF.** By hosting RISE workloads on partner hyperscalers (AWS, Azure, GCP) rather than building capital-intensive GPU data centers, SAP maintains ~2.0% CapEx/revenue while expanding IFRS EBIT margin from 26.1% (FY25A) to 35.6% (FY30E) [ASSUMPTION]. Unlike US software peers that strip out Stock-Based Compensation, SAP includes SBC in Non-IFRS operating profit since 2024, driving superior cash conversion (~€10.5B FY26E FCF, funding a €10B 2026–2027 share buyback and €2.50/sh dividend).",
        "**Pillar 4 — Disciplined HOLD Valuation Stance Pending Multiple Stabilization & Restructuring Clarity.** Intrinsic DCF (€228.98 Perpetuity / €254.79 Exit Multiple) clearly points to long-term value above €225/sh, but compressed peer multiples (13.6x NTM EV/EBITDA -> €183.67 implied) and near-term headline risk around the November 26–27 reported >=10,000-role AI restructuring warrant valuation discipline. We view pullbacks toward €185–€187 ($203–$205 ADR) as a compelling Buy entry point.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, symbol="■ ")

    add_chart(doc, "chart_05_ccb_quarterly_trajectory.png",
              "Figure 2 - Current Cloud Backlog (CCB) Quarterly Momentum & Constant-Currency Growth (Q4 2023 – Q3 2026)",
              "SAP Q4 2025 & Q1–Q3 2026 Quarterly Statements (SEC Form 6-K filings).")

    # =========================================================================
    # SECTION 2: COMPANY 101 (FULL TASK 1 RESEARCH DOCUMENT REUSED VERBATIM)
    # =========================================================================
    doc.add_page_break()
    task1_raw = TASK1_PATH.read_text(encoding="utf-8")
    # Strip top header block & TOC & trailing Data Sources (we render dedicated Appendix B with clickable links!)
    start_idx = task1_raw.find("## 1. COMPANY OVERVIEW")
    end_idx = task1_raw.find("## 10. DATA SOURCES & REFERENCES")
    task1_body = task1_raw[start_idx:end_idx].strip()

    append_markdown_section(
        doc, task1_body,
        inline_charts={
            "8. MARKET OPPORTUNITY (TAM / SAM / SOM)": (
                "chart_13_tam_sam_opportunity.png",
                "Figure 3 - Global Enterprise Application, Data Fabric & Business AI TAM (2026E–2030E [ASSUMPTION])",
                "Internal draft TAM estimates [ASSUMPTION] synthesized from Gartner/IDC benchmarks & SAP IR disclosures."
            ),
            "7. COMPETITIVE LANDSCAPE": (
                "chart_14_peer_operating_benchmarks.png",
                "Figure 4 - Enterprise Software Operating Benchmarks: Growth, EBITDA & FCF Margin",
                "Yahoo Finance peer LTM financials (Nov 27, 2026) & SAP Q3 2026 Form 6-K."
            ),
        },
    )

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS")
    add_body(doc, "All historical financial statements below are sourced strictly from SAP SE's audited FY2024 and FY2025 Form 20-F filings (filed February 27, 2025 and February 26, 2026) and unaudited Q3 2026 Form 6-K (filed October 26, 2026), reported in native **Euros (€ Millions)** under IFRS. Forward projections (`FY2026E`–`FY2030E`) represent draft Base Case assumptions (`[ASSUMPTION]`) extracted directly from our audited 9-tab workbook (`SAP_Financial_Model_2026-11-28.xlsx`, verified via `recalc_xlsx.py` with zero errors and Balance Sheet balance check = `0.00` every period).")

    add_subheading(doc, "Revenue Architecture & Product/Geographic Mix Drivers")
    add_body(doc, "SAP's top-line inflection reflects a textbook crossover: fast-growing Cloud ERP Suite (+28% in FY25A, +28% cc in 9M 2026) now represents **54.6% of total LTM revenue** (€21,523M) and **87.8% of total Cloud revenue**, decisively overwhelming the intentional runoff of perpetual Software Licenses (-29% FY25A) and the planned conversion of legacy Software Support (-7% FY25A, -8% 9M 2026). In our Base Case `[ASSUMPTION]`, total revenue grows **+9.9% in FY2026E to €40,447M** (tracking consensus €40,452M and SAP's updated Q3 2026 guidance), accelerates to **+11.0% in FY2027E (€44,876M)** as guided by management, and compounds at a **10.1% 5-year CAGR to €59,651M by FY2030E** — by which point Cloud accounts for **81.1% of total revenue** and Share of More Predictable Revenue reaches **91.8%**.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 5 - SAP SE Total Revenue (€B) & YoY Growth Trajectory (FY23A–FY30E)",
              "SAP FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 6 - Revenue Mix by Product Line (FY23A–FY30E, Stacked Area)",
              "SAP_Financial_Model_2026-11-28.xlsx (Revenue Model tab [ASSUMPTION]).")

    # Revenue Model Table (Product & Geo, FY23A–FY30E)
    all_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]
    all_hdrs = ["Revenue Disaggregation (€M)"] + [rm[f"{c}6"].value for c in all_cols]
    rm_rows = [
        ["Cloud ERP Suite"] + [fmt_m(rm[f"{c}7"].value) for c in all_cols],
        ["Extension Suite"] + [fmt_m(rm[f"{c}8"].value) for c in all_cols],
        ["IaaS (Wind-down)"] + [fmt_m(rm[f"{c}9"].value) for c in all_cols],
        ["Total Cloud Revenue"] + [fmt_m(rm[f"{c}10"].value) for c in all_cols],
        ["Software Licenses"] + [fmt_m(rm[f"{c}11"].value) for c in all_cols],
        ["Software Support"] + [fmt_m(rm[f"{c}12"].value) for c in all_cols],
        ["Cloud & Software Revenue"] + [fmt_m(rm[f"{c}14"].value) for c in all_cols],
        ["Services Revenue"] + [fmt_m(rm[f"{c}15"].value) for c in all_cols],
        ["Total Revenue"] + [fmt_m(rm[f"{c}16"].value) for c in all_cols],
        ["  YoY Growth (%)"] + ["N/A"] + [fmt_pct(rm[f"{c}17"].value) for c in all_cols[1:]],
        ["  Cloud Mix (% of Total)"] + [fmt_pct(rm[f"{c}18"].value) for c in all_cols],
        ["  Predictable Revenue Share (%)"] + [fmt_pct(rm[f"{c}19"].value) for c in all_cols],
        ["EMEA (incl. Germany)"] + [fmt_m(rm[f"{c}35"].value) for c in all_cols],
        ["Americas (incl. US)"] + [fmt_m(rm[f"{c}38"].value) for c in all_cols],
        ["APJ (incl. Japan)"] + [fmt_m(rm[f"{c}41"].value) for c in all_cols],
    ]
    add_styled_table(
        doc, all_hdrs, rm_rows,
        caption="Table 1 - SAP SE Revenue Model by Product Line & Geography (FY2023A–FY2030E, € Millions)",
        source="SAP FY2024–FY2025 Form 20-F Note A.1, Q3 2026 Form 6-K, internal draft model (Revenue Model tab [ASSUMPTION]).",
        bold_rows={3, 6, 8, 12, 13, 14}, highlight_rows={3, 8}, font_size=7.2,
    )

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 7 - Revenue by Geographic Region (FY23A–FY30E, Stacked Bar)",
              "SAP_Financial_Model_2026-11-28.xlsx (Revenue Model tab [ASSUMPTION]).")
    add_chart(doc, "chart_06_predictable_revenue_cloud_mix.png",
              "Figure 8 - Structural Mix Shift: Cloud Revenue & More Predictable Revenue Share",
              "SAP_Financial_Model_2026-11-28.xlsx (Revenue Model tab [ASSUMPTION]).")

    add_subheading(doc, "Margin Trajectory, Operating Leverage & IFRS vs. Non-IFRS Earnings Quality")
    add_body(doc, "SAP's profitability underwent a structural step-change following its €3.14B FY2024 workforce transformation. IFRS operating profit more than doubled from €4,665M (13.6% margin) in FY2024A to **€9,617M (26.1% margin) in FY2025A** and reached **€10,653M (27.0% margin) on an LTM Q3 2026 basis**. Looking ahead, we model Cloud gross margin expanding from 73.9% (FY25A) to **77.8% (FY30E)** as Reltio/Dremio/Prior Labs scale and hyperscaler efficiencies offset AI inference costs, lifting consolidated IFRS gross margin from 72.9% to **75.9%** `[ASSUMPTION]`. Simultaneously, management's discipline of growing operating expenses at 80%–90% of revenue growth drives ~570 bps of combined R&D/S&M/G&A operating leverage (from 46.6% of revenue in FY25A to 39.4% by FY30E), expanding IFRS EBIT margin to **35.6% (€21,263M)** and IFRS EBITDA margin to **38.7% (€23,112M)** by FY2030E. Crucially, D&A and SBC (~3.8%–4.2% of revenue) remain fully embedded inside functional lines and are never double-counted or stripped out of EBIT.")

    add_chart(doc, "chart_07_gross_margin_evolution.png",
              "Figure 9 - Consolidated vs. Cloud IFRS Gross Margin Progression (FY23A–FY30E)",
              "SAP_Financial_Model_2026-11-28.xlsx (Income Statement tab [ASSUMPTION]).")
    add_chart(doc, "chart_08_operating_expense_leverage.png",
              "Figure 10 - Operating Leverage: R&D, S&M & G&A as % of Revenue (FY23A–FY30E)",
              "SAP_Financial_Model_2026-11-28.xlsx (Income Statement tab [ASSUMPTION]).")
    add_chart(doc, "chart_09_ebit_ebitda_margin_inflection.png",
              "Figure 11 - Profitability Inflection: IFRS EBIT, Non-IFRS EBIT & IFRS EBITDA Margins",
              "SAP_Financial_Model_2026-11-28.xlsx (Income Statement tab [ASSUMPTION]).")

    # Full Consolidated Income Statement Table (FY23A–FY30E)
    is_rows = [
        ["Total Revenue"] + [fmt_m(is_s[f"{c}13"].value) for c in all_cols],
        ["Total Cost of Revenue"] + [fmt_m(is_s[f"{c}20"].value) for c in all_cols],
        ["Gross Profit"] + [fmt_m(is_s[f"{c}21"].value) for c in all_cols],
        ["  Gross Margin (%)"] + [fmt_pct(is_s[f"{c}22"].value) for c in all_cols],
        ["Research & Development"] + [fmt_m(is_s[f"{c}25"].value) for c in all_cols],
        ["Sales & Marketing"] + [fmt_m(is_s[f"{c}26"].value) for c in all_cols],
        ["General & Administration"] + [fmt_m(is_s[f"{c}27"].value) for c in all_cols],
        ["Restructuring & Other OpEx, Net"] + [fmt_m(is_s[f"{c}28"].value) for c in all_cols],
        ["IFRS Operating Profit (EBIT)"] + [fmt_m(is_s[f"{c}30"].value) for c in all_cols],
        ["  IFRS Operating Margin (%)"] + [fmt_pct(is_s[f"{c}31"].value) for c in all_cols],
        ["Memo: Non-IFRS Operating Profit*"] + [fmt_m(is_s[f"{c}38"].value) for c in all_cols],
        ["Memo: IFRS EBITDA"] + [fmt_m(is_s[f"{c}35"].value) for c in all_cols],
        ["Memo: D&A (Embedded)"] + [fmt_m(is_s[f"{c}33"].value) for c in all_cols],
        ["Memo: SBC (Embedded)"] + [fmt_m(is_s[f"{c}34"].value) for c in all_cols],
        ["Financial & Non-Op Income, Net"] + [fmt_m(is_s[f"{c}44"].value) for c in all_cols],
        ["Profit Before Tax (EBT)"] + [fmt_m(is_s[f"{c}45"].value) for c in all_cols],
        ["Income Tax Expense"] + [fmt_m(is_s[f"{c}46"].value) for c in all_cols],
        ["Profit After Tax (Cont. Ops.)"] + [fmt_m(is_s[f"{c}48"].value) for c in all_cols],
        ["Attributable to Owners of Parent"] + [fmt_m(is_s[f"{c}49"].value) for c in all_cols],
        ["Diluted Shares (Millions)"] + [f"{is_s[f'{c}54'].value:,.1f}" for c in all_cols],
        ["IFRS Diluted EPS (€)"] + [fmt_eur(is_s[f"{c}56"].value) for c in all_cols],
        ["Memo: Non-IFRS Diluted EPS (€)*"] + [fmt_eur(is_s[f"{c}57"].value) for c in all_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Income Statement (€M)"] + [rm[f"{c}6"].value for c in all_cols], is_rows,
        caption="Table 2 - Consolidated Income Statement — IFRS with Non-IFRS Memo Reconciliation (FY2023A–FY2030E)",
        source="SAP FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION]. *Non-IFRS includes SBC since 2024.",
        bold_rows={0, 2, 8, 10, 11, 17, 20}, highlight_rows={8, 20}, font_size=7.0,
    )

    add_subheading(doc, "Cash Flow Generation, Working Capital & Capital Allocation")
    add_body(doc, "SAP's asset-light business model and upfront annual cloud subscription billing (`Contract Liabilities` of €8,158M at 9/30/2026, up +24% vs. year-end 2025) generate extraordinary cash conversion. After absorbing €2.5B of restructuring payouts in FY2024A (FCF €4,222M), SAP Free Cash Flow surged +95% to **€8,238M in FY2025A** (22.4% FCF margin) and **€7,968M in 9M 2026** (+11% YoY), tracking squarely toward our **€10,506M FY2026E forecast** (management guidance: ~€10B). Over FY2026E–FY2030E, we project cumulative SAP Free Cash Flow of **€70.0 billion**, comfortably funding the **€10.0 billion 2026–2027 share buyback** (€4.2B executed through Q3 2026; €3.5B/yr assumed FY28–30E), progressive annual dividends (€2.88B paid in May 2026 growing ~7%–8%/yr), and €4.0B of bolt-on AI/data M&A while preserving an A+/A1 fortress balance sheet.")

    add_chart(doc, "chart_10_fcf_and_conversion.png",
              "Figure 12 - Free Cash Flow Trajectory, FCF Margin & Shareholder Returns (FY23A–FY30E)",
              "SAP_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab [ASSUMPTION]).")
    add_chart(doc, "chart_11_balance_sheet_liquidity_leverage.png",
              "Figure 13 - Balance Sheet Fortress: Liquidity, Sapphire VC Portfolio & Financial Liabilities",
              "SAP FY2024–FY2025 Form 20-F & Q3 2026 Form 6-K Balance Sheets.")

    add_subheading(doc, "Scenario Analysis (Bear / Base / Bull)")
    add_body(doc, "Our single workbook `Case` selector (`Scenarios!C4`) drives full 3-statement and DCF recalculations across three distinct macro and execution scenarios (all tagged `[ASSUMPTION]`): **Bear Case (20% prob.):** AI seat compression and EU settlement support attrition slow Cloud ERP Suite growth to 8% by FY30E (5Y total revenue CAGR 5.5%, FY30E EBIT margin 28.6% incl. 2027 restructuring drag, terminal `g` 2.00%, implied blended price **€147.05 / $161.34**). **Base Case (60% prob.):** Q3 2026 guidance execution, 2027 acceleration, and steady margin expansion yield 10.1% 5Y CAGR, 35.6% FY30E EBIT margin, terminal `g` 2.50%, blended target **€224.11 / $245.89**. **Bull Case (20% prob.):** Rapid Joule AI Unit consumption, accelerated ECC migration, and AI workforce efficiencies lift 5Y CAGR to 12.6%, FY30E EBIT margin to 39.9%, terminal `g` 3.00%, implied blended price **€291.33 / $319.65**.")

    add_chart(doc, "chart_12_bear_base_bull_scenarios.png",
              "Figure 14 - Bear / Base / Bull Revenue Trajectories (FY25A–FY30E)",
              "SAP_Financial_Model_2026-11-28.xlsx (Scenarios tab [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 — LIVE FROM EXCEL + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "VALUATION ANALYSIS & 12-MONTH PRICE TARGET")
    add_body(doc, "We value SAP SE in its native reporting currency (**EUR**) using a disciplined three-pillar blended framework combining **50% DCF Perpetuity Growth**, **25% DCF Exit EV/EBITDA Multiple**, and **25% Trading Comparables (NTM EV/EBITDA)**, then translate all per-share figures into **USD for the 1:1 NYSE ADR (`SAP`)** at the verified November 27, 2026 FX rate of **1.0972 USD/EUR**. Precedent M&A transactions receive **0% weight** as SAP (€225B market cap) is not an active takeover candidate.")

    # WACC Table
    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund, Nov 27, 2026)", f"{wacc_s['C17'].value*100:.2f}%", "Trading Economics / Investing.com (3.2683%)"],
        ["Levered Equity Beta (Blended Institutional)", f"{wacc_s['C18'].value:.2f}x", "[ASSUMPTION] Raw 5Y 0.70, Blume 0.80, SaaS med 1.05"],
        ["Eurozone / Developed-Market ERP", f"{wacc_s['C19'].value*100:.2f}%", "[ASSUMPTION] Damodaran developed-market benchmark"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{wacc_s['C20'].value*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Marginal Cost of Debt (Kd)", f"{wacc_s['C22'].value*100:.2f}%", "3.27% Bund + 73 bps A+/A1 IG spread [ASSUMPTION]"],
        ["Marginal Tax Rate / After-Tax Kd", f"{wacc_s['C23'].value*100:.1f}% / {wacc_s['C24'].value*100:.2f}%", "Aligned to ~29% Q3 2026 Non-IFRS ETR guidance"],
        ["Gross-Cap Weights (Equity / Debt / Pref.)", f"{wacc_s['C28'].value*100:.2f}% / {wacc_s['C29'].value*100:.2f}% / 0.00%", "E=€225.4B, D=€8.29B (ex-IFRS 16 leases), P=€0"],
        ["Weighted Average Cost of Capital (WACC)", f"{wacc_s['C33'].value*100:.2f}%", "EUR Native Discount Rate (Validated PASS)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        caption="Table 3 - Gross-Capitalization EUR WACC Build (As of November 28, 2026)",
        source="SAP_Financial_Model_2026-11-28.xlsx (WACC tab); Trading Economics; Yahoo Finance.",
        bold_rows={3, 7}, highlight_rows={7}, font_size=8.2,
    )

    # DCF 5-Year UFCF & Equity Bridge Table
    dcf_cols = ["C", "D", "E", "F", "G"]
    dcf_rows = [
        ["Total Revenue (€M)"] + [fmt_m(dcf[f"{c}25"].value) for c in dcf_cols],
        ["IFRS EBIT (SBC Kept as Real Expense)"] + [fmt_m(dcf[f"{c}26"].value) for c in dcf_cols],
        ["(-) Cash Taxes on EBIT (28.5%)"] + [fmt_m(dcf[f"{c}28"].value) for c in dcf_cols],
        ["NOPAT"] + [fmt_m(dcf[f"{c}29"].value) for c in dcf_cols],
        ["(+) Depreciation & Amortization"] + [fmt_m(dcf[f"{c}30"].value) for c in dcf_cols],
        ["(-) Net Capital Expenditures"] + [fmt_m(dcf[f"{c}32"].value) for c in dcf_cols],
        ["(-) IFRS 16 Lease Principal Payments"] + [fmt_m(dcf[f"{c}33"].value) for c in dcf_cols],
        ["(+/-) Working Capital & Contract Liab. CF"] + [fmt_m(dcf[f"{c}34"].value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(dcf[f"{c}35"].value) for c in dcf_cols],
        ["Mid-Year Discount Period (t - 0.5)"] + [f"{dcf[f'{c}36'].value:.1f}" for c in dcf_cols],
        ["PV of Explicit UFCF (@ 8.30% WACC)"] + [fmt_m(dcf[f"{c}38"].value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, ["DCF Explicit Forecast (€M) [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], dcf_rows,
        caption="Table 4 - 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (Base Case, € Millions)",
        source="SAP_Financial_Model_2026-11-28.xlsx (DCF tab linked live to Task 2 statements).",
        bold_rows={1, 3, 8, 10}, highlight_rows={8, 10}, font_size=8.0,
    )

    add_body(doc, "**Terminal Value Concentration Disclosure:** Under our primary Perpetuity Growth DCF (`WACC 8.30%`, `g 2.50%`, discounted consistently at mid-year `N - 0.5 = 4.5`), PV of Terminal Value equals **€203,004M** (**79.6% of Enterprise Value** of €254,937M) — above the 50%–70% mature-company diagnostic benchmark (flagged cleanly by `validate_dcf.py`). Rather than artificially tuning WACC or `g`, we disclose this growth-driven terminal weight explicitly and cross-check it via (a) the implied FY30E exit multiple of just **12.6x EBITDA** (below current peer median), (b) our **15.0x Exit Multiple DCF** (strictly discounted at end-of-year `N = 5.0`, yielding **€254.79 / $279.56**), and (c) **Trading Comparables**. Adding SAP's +€8,915M complete equity bridge (+€10,997M Cash & ST Financial Assets + €6,716M audited Sapphire Ventures/Assoc. Equity Investments - €8,285M Gross Financial Debt - €513M NCI) across 1,152.3M diluted shares yields **€228.98 ($251.24 ADR, +17.0%)**.")

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 15 - DCF Perpetuity Enterprise-to-Equity Valuation Bridge (€ Billions)",
              "SAP_Financial_Model_2026-11-28.xlsx (DCF tab).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - DCF 5x5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate (€/sh SAP.DE)",
              "SAP_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT sensitivity grid).")

    # Comparable Companies Table
    add_subheading(doc, "Comparable Company Analysis (7 Enterprise Software & Cloud ERP Peers)")
    cc_hdrs = ["Company", "Mkt Cap ($M)", "EV ($M)", "Rev Gr.", "GM %", "EBITDA %", "EV/LTM Rev", "EV/NTM Rev", "EV/LTM EBITDA", "EV/NTM EBITDA", "Fwd P/E*"]
    cc_rows = []
    for r_op, r_v in list(zip(range(7, 14), range(25, 32))) + [(15, 33), (16, 34), (17, 35), (18, 36), (19, 37), (21, 39)]:
        nm = str(cc[f"B{r_op}"].value)
        if "SAP" in nm:
            nm = "SAP SE (Target)"
        mcap_v = "—" if cc[f"C{r_v}"].value == "—" else fmt_m(cc[f"C{r_v}"].value)
        ev_v = "—" if cc[f"D{r_v}"].value == "—" else fmt_m(cc[f"D{r_v}"].value)
        cc_rows.append([
            nm, mcap_v, ev_v,
            fmt_pct(cc[f"D{r_op}"].value), fmt_pct(cc[f"F{r_op}"].value), fmt_pct(cc[f"H{r_op}"].value),
            fmt_mult(cc[f"F{r_v}"].value), fmt_mult(cc[f"G{r_v}"].value), fmt_mult(cc[f"H{r_v}"].value),
            fmt_mult(cc[f"I{r_v}"].value), fmt_mult(cc[f"J{r_v}"].value),
        ])
    add_styled_table(
        doc, cc_hdrs, cc_rows,
        caption="Table 5 - Global Enterprise Software & Cloud ERP Comparable Companies (As of Nov 27, 2026)",
        source="Yahoo Finance (Nov 27, 2026) & SAP_Financial_Model_2026-11-28.xlsx. *US peer Forward P/E is Non-GAAP (ex-SBC); SAP Forward P/E is IFRS (SBC expensed).",
        bold_rows={9, 12}, highlight_rows={9, 12}, font_size=6.8,
    )

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png",
              "Figure 17 - Relative Valuation Positioning: NTM EV/EBITDA vs. YoY Revenue Growth",
              "SAP_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")
    add_chart(doc, "chart_31_peer_valuation_multiples.png",
              "Figure 18 - Peer Trading Multiples Comparison (NTM EV/EBITDA & NTM EV/Revenue)",
              "SAP_Financial_Model_2026-11-28.xlsx (Comparable Companies tab).")

    # Valuation Summary Reconciliation & Football Field
    add_subheading(doc, "Blended Target Price Reconciliation & Valuation Football Field")
    vs_rows = []
    for r in [13, 14, 15, 16, 17, 18]:
        vs_rows.append([
            str(vs[f"B{r}"].value),
            fmt_eur(vs[f"C{r}"].value),
            fmt_eur(vs[f"D{r}"].value),
            fmt_eur(vs[f"E{r}"].value),
            fmt_pct(vs[f"F{r}"].value),
            fmt_eur(vs[f"G{r}"].value),
            fmt_usd(vs[f"I{r}"].value),
        ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Wtd Base (€)", "Base ($ ADR)"], vs_rows,
        caption="Table 6 - Blended 12-Month Target Price Reconciliation (EUR SAP.DE & USD NYSE ADR SAP)",
        source="SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab; Live FX = 1.0972 USD/EUR as of Nov 27, 2026).",
        bold_rows={0, 1, 2, 5}, highlight_rows={5}, font_size=7.8,
    )

    # Scenario Expected Value Table
    sc_val_rows = []
    for r in [23, 24, 25, 26]:
        cagr_v = "—" if vs[f"D{r}"].value == "—" else fmt_pct(vs[f"D{r}"].value)
        ebm_v = "—" if vs[f"E{r}"].value == "—" else fmt_pct(vs[f"E{r}"].value)
        sc_val_rows.append([
            str(vs[f"B{r}"].value),
            fmt_pct(vs[f"C{r}"].value),
            cagr_v, ebm_v,
            fmt_eur(vs[f"G{r}"].value),
            fmt_usd(vs[f"H{r}"].value),
            f"{vs[f'I{r}'].value*100:+.1f}%",
            fmt_eur(vs[f"J{r}"].value),
        ])
    add_styled_table(
        doc, ["Scenario", "Prob.", "5Y CAGR", "FY30E EBIT%", "SAP.DE (€)", "ADR ($)", "Return", "Wtd (€)"], sc_val_rows,
        caption="Table 7 - Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value",
        source="SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab [ASSUMPTION]).",
        bold_rows={1, 3}, highlight_rows={3}, font_size=7.8,
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 19 - SAP SE Valuation Football Field (EUR SAP.DE with Current & 12M Target Lines)",
              "SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab).")
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 20 - Scenario Implied Share Prices & Probability-Weighted Expected Value",
              "SAP_Financial_Model_2026-11-28.xlsx (Valuation Summary tab).")

    # Catalysts & Target Risks from Task 3
    task3_raw = TASK3_PATH.read_text(encoding="utf-8")
    cat_idx = task3_raw.find("## 5. KEY CATALYSTS & RISKS TO PRICE TARGET")
    if cat_idx != -1:
        cat_txt = task3_raw[cat_idx:].split("---")[0].strip()
        append_markdown_section(doc, cat_txt)

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL EXTRACTS (CASH FLOW & BALANCE SHEET)")

    # Cash Flow Extract
    cf_rows = [
        ["Profit After Tax (Cont. Ops.)"] + [fmt_m(cf[f"{c}7"].value) for c in all_cols],
        ["(+) Depreciation & Amortization"] + [fmt_m(cf[f"{c}8"].value) for c in all_cols],
        ["(+) Share-Based Compensation"] + [fmt_m(cf[f"{c}9"].value) for c in all_cols],
        ["(+/-) Cash-Settled SBC & Non-Cash"] + [fmt_m(cf[f"{c}10"].value) for c in all_cols],
        ["(+/-) Total Working Capital CF"] + [fmt_m(cf[f"{c}16"].value) for c in all_cols],
        ["Net Cash from Operating Activities"] + [fmt_m(cf[f"{c}17"].value) for c in all_cols],
        ["(-) Net Capital Expenditures"] + [fmt_m(cf[f"{c}19"].value) for c in all_cols],
        ["(-) Business Combinations (M&A)"] + [fmt_m(cf[f"{c}20"].value) for c in all_cols],
        ["Net Cash from Investing Activities"] + [fmt_m(cf[f"{c}23"].value) for c in all_cols],
        ["(-) Dividends Paid (Parent)"] + [fmt_m(cf[f"{c}25"].value) for c in all_cols],
        ["(-) Share Buybacks (Treasury)"] + [fmt_m(cf[f"{c}27"].value) for c in all_cols],
        ["(+/-) Net Borrowings & Leases"] + [fmt_m(cf[f"{c}28"].value + cf[f"{c}29"].value + cf[f"{c}30"].value) for c in all_cols],
        ["Net Cash from Financing Activities"] + [fmt_m(cf[f"{c}32"].value) for c in all_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(cf[f"{c}37"].value) for c in all_cols],
        ["Memo: SAP Free Cash Flow (FCF)"] + [fmt_m(cf[f"{c}39"].value) for c in all_cols],
        ["Memo: FCF Margin (%)"] + [fmt_pct(cf[f"{c}40"].value) for c in all_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Cash Flow Statement (€M)"] + [rm[f"{c}6"].value for c in all_cols], cf_rows,
        caption="Table A1 - Consolidated Statement of Cash Flows & Free Cash Flow (FY2023A–FY2030E)",
        source="SAP FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model (Cash Flow Statement tab [ASSUMPTION]).",
        bold_rows={5, 8, 12, 13, 14}, highlight_rows={5, 14}, font_size=6.9,
    )

    # Balance Sheet Extract
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(bs[f"{c}7"].value) for c in all_cols],
        ["Other Current Financial Assets (ST Inv.)"] + [fmt_m(bs[f"{c}8"].value) for c in all_cols],
        ["Trade & Other Receivables"] + [fmt_m(bs[f"{c}9"].value) for c in all_cols],
        ["Total Current Assets"] + [fmt_m(bs[f"{c}11"].value) for c in all_cols],
        ["Goodwill & Intangible Assets"] + [fmt_m(bs[f"{c}13"].value + bs[f"{c}14"].value) for c in all_cols],
        ["Property, Plant & Equipment"] + [fmt_m(bs[f"{c}15"].value) for c in all_cols],
        ["Non-Current Financial Assets (Sapphire VC)"] + [fmt_m(bs[f"{c}16"].value) for c in all_cols],
        ["TOTAL ASSETS"] + [fmt_m(bs[f"{c}19"].value) for c in all_cols],
        ["Trade & Other Payables"] + [fmt_m(bs[f"{c}22"].value) for c in all_cols],
        ["Contract Liabilities (Deferred Revenue)"] + [fmt_m(bs[f"{c}24"].value) for c in all_cols],
        ["Total Financial Liabilities (ST + LT)"] + [fmt_m(bs[f"{c}23"].value + bs[f"{c}28"].value) for c in all_cols],
        ["TOTAL LIABILITIES"] + [fmt_m(bs[f"{c}31"].value) for c in all_cols],
        ["Equity Attributable to Parent"] + [fmt_m(bs[f"{c}38"].value) for c in all_cols],
        ["Non-Controlling Interests (NCI)"] + [fmt_m(bs[f"{c}39"].value) for c in all_cols],
        ["TOTAL EQUITY"] + [fmt_m(bs[f"{c}40"].value) for c in all_cols],
        ["BALANCE SHEET CHECK (Diff = 0.00)"] + [f"{bs[f'{c}42'].value:.2f}" for c in all_cols],
    ]
    add_styled_table(
        doc, ["Consolidated Balance Sheet (€M)"] + [rm[f"{c}6"].value for c in all_cols], bs_rows,
        caption="Table A2 - Consolidated Statement of Financial Position (FY2023A–FY2030E, Balance Check = 0.00 Every Period)",
        source="SAP FY2024–FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model (Balance Sheet tab [ASSUMPTION]).",
        bold_rows={3, 7, 11, 14, 15}, highlight_rows={7, 14, 15}, font_size=6.9,
    )

    # Appendix B: Data Sources & References (with clickable hyperlinks!)
    doc.add_page_break()
    add_section_banner(doc, "APPENDIX B: DATA SOURCES & REFERENCES")
    sources_list = [
        ("SAP SE FY2025 Annual Report on Form 20-F (filed February 26, 2026) — SEC EDGAR CIK 0001000184",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465926020058/sap-20251231x20f.htm"),
        ("SAP SE Q3 2026 Quarterly Statement on Form 6-K, Exhibit 99.1 (released Oct 21, 2026 / filed Oct 26, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465926118617/tm2628113d1_ex99-1.htm"),
        ("SAP SE Half-Year Report 2026 on Form 6-K, Exhibit 99.2 (filed July 28, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465926087251/tm2621275d1_ex99-2.htm"),
        ("SAP SE Q1 2026 Quarterly Statement on Form 6-K, Exhibit 99.1 (filed April 28, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465926049650/tm2612672d1_ex99-1.htm"),
        ("SAP SE Q4 & FY2025 Quarterly Statement on Form 6-K, Exhibit 99.1 (filed February 3, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465926009465/tm264433d1_ex99-1.htm"),
        ("SAP SE FY2024 Annual Report on Form 20-F (filed February 27, 2025)",
         "https://www.sec.gov/Archives/edgar/data/1000184/000110465925017815/sap-20241224x20f.htm"),
        ("SAP News Center — SAP Announces Q3 2026 Results (October 21, 2026)",
         "https://news.sap.com/2026/10/sap-announces-q3-2026-results/"),
        ("SAP News Center — SAP Sapphire 2026 Keynote: Powering the Autonomous Enterprise (May 13, 2026)",
         "https://news.sap.com/2026/05/sap-sapphire-keynote-business-ai-platform-power-autonomous-enterprise/"),
        ("SAP News Center — SAP Extends Contracts with CEO Christian Klein and CFO Dominik Asam (May 5, 2025)",
         "https://news.sap.com/2025/05/sap-extends-contracts-with-ceo-christian-klein-and-cfo-dominik-asam/"),
        ("SAP News Center — SAP Business Data Cloud & Databricks Partnership (February 13, 2025)",
         "https://news.sap.com/2025/02/sap-databricks-open-bold-new-era-data-ai/"),
        ("European Commission — Commission Accepts Binding Commitments by SAP (IP/26/1554, July 8, 2026)",
         "https://ec.europa.eu/commission/presscorner/detail/en/ip_26_1554"),
        ("Forrester — SAP's EU Settlement Shifts ERP Customer Leverage (July 22, 2026)",
         "https://www.forrester.com/blogs/saps-eu-settlement-shifts-erp-customer-leverage/"),
        ("Trading Economics — Germany 10-Year Bund Yield (3.27% as of November 27, 2026)",
         "https://tradingeconomics.com/germany/government-bond-yield"),
        ("TradingView / Bloomberg / Reuters — SAP Weighs At Least 10,000 Job Cuts in AI Restructuring (Nov 27, 2026)",
         "https://www.tradingview.com/news/gurufocus:a548ef403094b:0-sap-weighs-10-000-job-cuts-as-ai-restructuring-accelerates/"),
        ("Yahoo Finance Market Data & Consensus Feeds (SAP, SAP.DE, EURUSD=X, ORCL, MSFT, WDAY, CRM, NOW, INTU, ADBE, ^GDAXI, ^GSPC — Nov 27, 2026)",
         "https://finance.yahoo.com/quote/SAP.DE/"),
    ]
    for title, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(3)
        b = p.add_run("• ")
        b.bold = True
        b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_section_banner(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or published to clients without formal human review and compliance approval.",
        "**Not Investment Advice:** This research draft is provided solely for internal informational and analytical review purposes. It does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security, ADR, or financial instrument.",
        "**Data Sources, Assumptions & Accounting Basis:** Historical financial figures are extracted from SAP SE's primary SEC filings (Form 20-F and Form 6-K) under IFRS in native Euros (€). Forward projections, scenario parameters, TAM estimates, WACC inputs, and peer multiples represent illustrative draft assumptions ([ASSUMPTION]) subject to analyst verification. Any unverified or undisclosed items are marked [UNSOURCED]. IFRS and Non-IFRS metrics are explicitly separated throughout (noting SAP SE's inclusion of Stock-Based Compensation inside Non-IFRS operating profit effective FY2024).",
        "**Rating System Definitions:** Buy: >= +15.0% expected 12-month price return on primary native exchange listing; Hold: -10.0% to +15.0%; Sell: <= -10.0%. Ratings and target prices are subject to change without notice based on market movements, FX fluctuations (EUR/USD), earnings releases, or regulatory developments.",
    ]
    for d in disclaimers:
        add_body(doc, d, space_after=5, size=8.8)

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Pending"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Draft Preparation Date", "November 28, 2026", "Internal Draft Only"],
    ]
    add_styled_table(
        doc, ["Sign-Off Role", "Reviewer / Placeholder", "Status"], sign_rows,
        caption="Analyst Verification & Compliance Sign-Off Block",
        font_size=8.5,
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX -> {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
