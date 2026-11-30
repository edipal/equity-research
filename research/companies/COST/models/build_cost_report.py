#!/usr/bin/env python3
"""
Costco Wholesale Corporation (NASDAQ: COST) — Task 5 Report Assembly
Programmatically builds COST_Initiation_Report_2026-11-28.docx using python-docx
reading cached values directly from the LibreOffice-recalculated Excel workbook,
Task 1 & Task 3 prose, and all 18 300-DPI charts from Task 4.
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

# Paths
BASE = Path("research/companies/COST")
MODEL_PATH = BASE / "models/COST_Financial_Model_2026-11-28.xlsx"
TASK1_PATH = BASE / "reports/COST_Research_Document_2026-11-28.md"
TASK3_PATH = BASE / "reports/COST_Valuation_Analysis_2026-11-28.md"
CHART_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/COST_Initiation_Report_2026-11-28.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_HDR = "D9E1F2"
HEX_ZEBRA = "F7F9FC"
HEX_OUT = "BDD7EE"
HEX_RED_BG = "FCE4D6"
HEX_RED_TXT = "C00000"
RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# Load audited Excel model cached values
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wa = wb["WACC"]
ws_dcf = wb["DCF"]
ws_cp = wb["Comparable Companies"]
ws_vs = wb["Valuation Summary"]


# ---------------------------------------------------------------------------
# XML / DOCX HELPERS
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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


def add_rich_runs(p, text, font_size=9.5, base_color=RGB_DARK):
    """Convert inline **bold**, *italic*, and `code` cleanly with zero markdown syntax left."""
    # Strip backticks first (keep contents cleanly)
    text = text.replace("`", "")
    # Convert markdown links [label](url) to plain label (appendix has full clickable links)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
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


def add_section_banner(doc, title, level=1):
    h = doc.add_heading(title.replace("`", ""), level=level)
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4)
    h.paragraph_format.keep_with_next = True
    for r in h.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = RGB_NAVY if level == 1 else RGB_BLUE
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        h._p.get_or_add_pPr().append(pBdr)
    return h


def add_body_p(doc, text, space_after=4.5, font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text, marker="■ ", font_size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.font.name = "Calibri"
    mr.font.size = Pt(font_size)
    mr.font.color.rgb = RGB_NAVY
    mr.bold = True
    add_rich_runs(p, text, font_size=font_size)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, highlight_rows=None, source_note=None, font_size=8.0):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h_text).replace("**", "").replace("*", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = HEX_OUT if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=22, bottom=22, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            txt = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and (str(val).startswith("**") or "Total" in txt or "BLENDED" in txt or "Costco" in txt))
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.5)
        sr.italic = True
        sr.font.color.rgb = RGB_GREY
    return tbl


FIG_COUNTER = 1


def add_chart(doc, fname, title, source, width_inches=5.9):
    global FIG_COUNTER
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(f"Figure {FIG_COUNTER} — {title}")
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(9.5)
    r_cap.bold = True
    r_cap.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHART_DIR / fname), width=Inches(min(width_inches, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(7)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(7.8)
    r_src.italic = True
    r_src.font.color.rgb = RGB_GREY
    FIG_COUNTER += 1


def render_markdown_section(doc, md_text):
    """Parse markdown prose, subheadings, bullets, and pipe tables into native python-docx elements."""
    lines = md_text.strip().splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line or line.startswith("---"):
            i += 1
            continue
        # Pipe table
        if line.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            hdr = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            hl = {idx for idx, r in enumerate(trows) if any("Total" in c or "Consolidated" in c or "**" in c for c in r[:1])}
            add_styled_table(doc, hdr, trows, right_align_from=1, highlight_rows=hl, font_size=7.8)
            continue
        if line.startswith("#### "):
            add_section_banner(doc, line[5:].strip(), level=3)
        elif line.startswith("### "):
            add_section_banner(doc, line[4:].strip(), level=2)
        elif line.startswith("## "):
            add_section_banner(doc, line[3:].strip(), level=1)
        elif line.startswith("- ") or line.startswith("* "):
            add_bullet_p(doc, line[2:].strip(), marker="• ")
        elif re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.)\s+(.*)$", line)
            add_bullet_p(doc, m.group(2).strip(), marker=f"{m.group(1)} ")
        elif line.startswith("*Source:") or line.startswith("*Notice:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(line.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8.0)
            r.italic = True
            r.font.color.rgb = RGB_GREY
        else:
            add_body_p(doc, line)
        i += 1


# ---------------------------------------------------------------------------
# EXTRACT MODEL HELPER FORMATTERS
# ---------------------------------------------------------------------------
def f_curr(v): return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"
def f_b(v): return f"${v/1000:,.1f}B"
def f_p(v): return f"${v:,.2f}"
def f_pct(v): return f"{v*100:.1f}%"
def f_pct2(v): return f"{v*100:.2f}%"
def f_x(v): return f"{v:.1f}x"


# ---------------------------------------------------------------------------
# INITIALIZE DOCUMENT & GLOBAL STYLES
# ---------------------------------------------------------------------------
doc = Document()
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.52)
    sec.bottom_margin = Inches(0.52)
    sec.left_margin = Inches(0.70)
    sec.right_margin = Inches(0.70)
    sec.different_first_page_header_footer = True

    # Running header (pages 2+)
    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Costco Wholesale Corporation (NASDAQ: COST)  |  Initiating Coverage")
    hr.font.name = "Calibri"
    hr.font.size = Pt(8.0)
    hr.font.color.rgb = RGB_GREY

    # Running footer (pages 2+) with live PAGE / NUMPAGES
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(8.0)
    fr1.font.color.rgb = RGB_GREY
    r_pg = fp.add_run()
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(8.0)
    r_pg.font.color.rgb = RGB_NAVY
    add_field(r_pg, "PAGE")
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(8.0)
    fr2.font.color.rgb = RGB_GREY
    r_num = fp.add_run()
    r_num.font.name = "Calibri"
    r_num.font.size = Pt(8.0)
    r_num.font.color.rgb = RGB_NAVY
    add_field(r_num, "NUMPAGES")

    # First-page footer
    f1 = sec.first_page_footer.paragraphs[0]
    f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    f1r = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
    f1r.font.name = "Calibri"
    f1r.font.size = Pt(7.5)
    f1r.bold = True
    f1r.font.color.rgb = RGB_RED

normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(9.5)
normal_style.font.color.rgb = RGB_DARK

# ===========================================================================
# PAGE 1: INITIATING COVERAGE TEARSHEET
# ===========================================================================
# Top Draft Warning Bar
p_warn = doc.add_paragraph()
p_warn.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_warn.paragraph_format.space_before = Pt(0)
p_warn.paragraph_format.space_after = Pt(3)
shd_w = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_RED_BG}"/>')
p_warn._p.get_or_add_pPr().append(shd_w)
rw = p_warn.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rw.font.name = "Calibri"
rw.font.size = Pt(8.2)
rw.bold = True
rw.font.color.rgb = RGB_RED

# Main Navy Header Banner
hdr_tbl = doc.add_table(rows=1, cols=2)
hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
c0, c1 = hdr_tbl.rows[0].cells
set_cell_shading(c0, HEX_NAVY)
set_cell_shading(c1, HEX_NAVY)
set_cell_margins(c0, top=40, bottom=40, left=90, right=50)
set_cell_margins(c1, top=40, bottom=40, left=50, right=90)
c0.width = Inches(4.9)
c1.width = Inches(2.2)

p0 = c0.paragraphs[0]
p0.paragraph_format.space_after = Pt(0)
r0a = p0.add_run("INITIATING COVERAGE\n")
r0a.font.name = "Calibri"; r0a.font.size = Pt(9.0); r0a.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r0b = p0.add_run("Costco Wholesale Corporation (NASDAQ: COST)")
r0b.font.name = "Calibri"; r0b.font.size = Pt(13.5); r0b.bold = True; r0b.font.color.rgb = RGB_WHITE

p1 = c1.paragraphs[0]
p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p1.paragraph_format.space_after = Pt(0)
r1a = p1.add_run("Consumer Staples / Retail\n")
r1a.font.name = "Calibri"; r1a.font.size = Pt(8.5); r1a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r1b = p1.add_run("November 28, 2026")
r1b.font.name = "Calibri"; r1b.font.size = Pt(10.0); r1b.bold = True; r1b.font.color.rgb = RGB_WHITE

# Top Two-Column Tearsheet Block: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
curr_p = ws_dcf["C8"].value
tgt_p = ws_vs["C16"].value
price_ret = ws_vs["C17"].value
tot_ret = ws_vs["C19"].value
rating = ws_vs["C20"].value
mcap = ws_dcf["C14"].value
pf_ev = ws_dcf["C23"].value

top_tbl = doc.add_table(rows=1, cols=2)
top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tl, tr = top_tbl.rows[0].cells
tl.width = Inches(3.05)
tr.width = Inches(4.05)
set_cell_shading(tl, "F2F6FA")
set_cell_margins(tl, top=35, bottom=35, left=70, right=70)
set_cell_margins(tr, top=15, bottom=15, left=50, right=15)

# Rating Box Content
pl = tl.paragraphs[0]
pl.paragraph_format.space_after = Pt(2)
rl_h = pl.add_run(f"RATING: {rating.upper()}   |   12M TARGET: {f_p(tgt_p)}")
rl_h.font.name = "Calibri"; rl_h.font.size = Pt(10.0); rl_h.bold = True; rl_h.font.color.rgb = RGB_RED

metrics_box = [
    ("Price (Nov 27, 2026, Ex-Div):", f"{f_p(curr_p)}"),
    ("Implied 12M Return (Price / Total):", f"{price_ret*100:+.1f}% / {tot_ret*100:+.1f}%"),
    ("52-Week Price Range:", "$844.06 – $1,123.67"),
    ("Market Cap (TSM Diluted):", f"${mcap/1000:,.1f}B (445.3M sh)"),
    ("Pro Forma EV (ex-$13.3B spec. div):", f"${pf_ev/1000:,.1f}B"),
    ("FY2026A / FY2027E P/E:", f"{curr_p/ws_is['G30'].value:.1f}x / {curr_p/ws_is['H30'].value:.1f}x"),
    ("Pro Forma EV / FY27E EBITDA:", f"{pf_ev/ws_is['H19'].value:.1f}x"),
    ("Next Catalyst:", "Q1 FY27 Earnings — Dec 10, 2026"),
]
for k, v in metrics_box:
    pm = tl.add_paragraph()
    pm.paragraph_format.space_before = Pt(0)
    pm.paragraph_format.space_after = Pt(1.0)
    rk = pm.add_run(f"{k} ")
    rk.font.name = "Calibri"; rk.font.size = Pt(7.9); rk.bold = True; rk.font.color.rgb = RGB_NAVY
    rv = pm.add_run(v)
    rv.font.name = "Calibri"; rv.font.size = Pt(7.9); rv.font.color.rgb = RGB_DARK

pa = tl.add_paragraph()
pa.paragraph_format.space_before = Pt(3)
pa.paragraph_format.space_after = Pt(0)
ra1 = pa.add_run("Analyst Review: ")
ra1.font.name = "Calibri"; ra1.font.size = Pt(7.4); ra1.bold = True; ra1.font.color.rgb = RGB_GREY
ra2 = pa.add_run("[ANALYST NAME — REVIEW REQUIRED] | [DATE]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
ra2.font.name = "Calibri"; ra2.font.size = Pt(7.4); ra2.font.color.rgb = RGB_DARK

# Right Cell: Figure 1 Stock Price Chart
pr_cap = tr.paragraphs[0]
pr_cap.paragraph_format.space_after = Pt(1)
rc1 = pr_cap.add_run("Figure 1 — COST 2-Year Share Price Performance vs. S&P 500")
rc1.font.name = "Calibri"; rc1.font.size = Pt(8.2); rc1.bold = True; rc1.font.color.rgb = RGB_NAVY
pr_img = tr.add_paragraph()
pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
pr_img.paragraph_format.space_after = Pt(1)
pr_img.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
pr_src = tr.add_paragraph()
pr_src.paragraph_format.space_after = Pt(0)
rs1 = pr_src.add_run("Source: Yahoo Finance (yfinance) daily closes through Nov 27, 2026; Internal Draft Model.")
rs1.font.name = "Calibri"; rs1.font.size = Pt(7.0); rs1.italic = True; rs1.font.color.rgb = RGB_GREY
FIG_COUNTER = 2  # Figure 1 placed on Page 1

# Thesis Headline Bar
p_bar = doc.add_paragraph()
p_bar.paragraph_format.space_before = Pt(3)
p_bar.paragraph_format.space_after = Pt(3)
shd_b = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_HDR}"/>')
p_bar._p.get_or_add_pPr().append(shd_b)
rb = p_bar.add_run("INITIATING COVERAGE — SELL  |  LEGENDARY MEMBERSHIP FORTRESS PRICED FOR PERFECTION AT ~50x FY27E P/E")
rb.font.name = "Calibri"; rb.font.size = Pt(9.0); rb.bold = True; rb.font.color.rgb = RGB_NAVY

# Page 1 Quantified Thesis Bullets (4 concise institutional bullets)
for btxt in [
    "**Unmatched Operational Moat Crosses $303B Revenue.** Costco delivered FY2026A total revenue of $303.2B (+10.1% YoY; +8% reported / +7% ex-gas/ex-FX comps), GAAP operating income of $11.69B (+12.5% YoY; 3.85% margin), and $9.38B Levered FCF across 939 warehouses (945 by Nov 10, 2026). Membership fees reached $5.91B (+11.0% YoY, 50.6% of EBIT) backed by 84.1M paid members, 50.3% Executive mix (75.2% of sales), and 92.3% U.S./Canada renewals (FY2026 Form 10-K, filed Oct 7, 2026).",
    "**CapEx Step-Up & Ex-Dividend Cash Drawdown Temper FY27E EPS Growth.** Management guided FY2027E CapEx up +16.6% YoY to ~$7.5B for 33 gross openings (28 net clubs), while the declared $30.00/sh special dividend (~$13.3B payable Dec 4, 2026; ex-div Nov 24) lowers pro forma cash from $21.3B to ~$8.0B. Lower interest income tempers FY2027E GAAP EPS growth to +6.4% ($22.09) before re-accelerating to +10%–12% in FY28E–FY31E [ASSUMPTION].",
    "**Extreme Multiple Leaves Zero Margin of Safety in a 4.94% 10Y Treasury World.** At $1,097.81 (ex-div), COST trades at 52.9x FY26A EPS, 49.7x FY27E EPS, 34.0x LTM EV/EBITDA, and a 1.92% trailing FCF yield—a 136% EV/EBITDA premium to retail peers (median 14.4x) and 47% above Walmart (23.2x). Blending Exit-Multiple DCF ($939.08 at 26.0x FY31E EBITDA, 40%), Perpetuity DCF ($393.18 at 9.11% WACC / 3.25% g, 20%), and Quality-Adjusted Comps ($946.72 EV/EBITDA, 20%; $839.36 P/E, 20%) yields $810.00 (-26.2%).",
    "**Asymmetric Downside & Catalysts.** Probability-Weighted Scenario value ($805.54: Bear $643 / Base $811 / Bull $993) confirms negative skew even in our Bull Case (-9.6%). Watch Q1 FY2027 earnings (Dec 10, 2026) and Walmart's $120 Walmart+/Sam's Plus bundle. Key upside risks: faster retail media monetization, 10Y Treasury yields falling <3.5%, or a stock split.",
]:
    bp = add_bullet_p(doc, btxt, font_size=8.1)
    bp.paragraph_format.space_after = Pt(2.2)
    bp.paragraph_format.line_spacing = 1.04

# Page 1 Bottom Financial & Valuation Metrics Table (FY24A - FY28E)
p1_cols = [5, 6, 7, 8, 9]  # Cols E..I = FY24A, FY25A, FY26A, FY27E, FY28E
p1_hdr = ["Financial & Valuation Summary ($M, except per share)"] + [ws_is.cell(4, c).value for c in p1_cols]
p1_rows = [
    ["Total Revenue ($M)"] + [f_curr(ws_is.cell(9, c).value) for c in p1_cols],
    ["  YoY Revenue Growth (%)"] + [f_pct(ws_is.cell(10, c).value) for c in p1_cols],
    ["Merchandise Gross Margin (% of Net Sales)"] + [f_pct(ws_is.cell(13, c).value) for c in p1_cols],
    ["GAAP Operating Income / EBIT ($M)"] + [f_curr(ws_is.cell(16, c).value) for c in p1_cols],
    ["GAAP EBITDA ($M; SBC Expensed)"] + [f_curr(ws_is.cell(19, c).value) for c in p1_cols],
    ["  GAAP EBITDA Margin (%)"] + [f_pct(ws_is.cell(20, c).value) for c in p1_cols],
    ["GAAP Diluted EPS ($)"] + [f_p(ws_is.cell(30, c).value) for c in p1_cols],
    ["Levered Free Cash Flow ($M)"] + [f_curr(ws_cf.cell(25, c).value) for c in p1_cols],
    ["P/E Multiple @ $1,097.81 (x)"] + [f_x(curr_p / ws_is.cell(30, c).value) for c in p1_cols],
    ["Pro Forma EV / Revenue (x)"] + [f"{pf_ev / ws_is.cell(9, c).value:.2f}x" for c in p1_cols],
    ["Pro Forma EV / GAAP EBITDA (x)"] + [f_x(pf_ev / ws_is.cell(19, c).value) for c in p1_cols],
]
add_styled_table(
    doc, p1_hdr, p1_rows,
    col_widths=[2.75, 0.85, 0.85, 0.85, 0.85, 0.85],
    right_align_from=1, highlight_rows={0, 6},
    source_note="Costco FY2024 & FY2026 Form 10-Ks (A = GAAP Actuals); Internal Draft Model (E = Base Case [ASSUMPTION]). EV adjusted for $13.3B ex-div special dividend.",
    font_size=7.6
)

doc.add_page_break()

# ===========================================================================
# PAGE 2: TABLE OF CONTENTS
# ===========================================================================
add_section_banner(doc, "Table of Contents", level=1)
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"
r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
p_toc_note = doc.add_paragraph()
r_tn = p_toc_note.add_run(
    "Note: Table of Contents fields populate automatically upon LibreOffice PDF export or Word 'Update Field'. "
    "All historical figures are sourced from SEC Form 10-K/DEF 14A/8-K filings; forward projections are tagged [ASSUMPTION]."
)
r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.5); r_tn.italic = True; r_tn.font.color.rgb = RGB_GREY
doc.add_page_break()

# ===========================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# ===========================================================================
add_section_banner(doc, "1. Investment Thesis & Key Investment Risks", level=1)
add_body_p(
    doc,
    "We initiate coverage of **Costco Wholesale Corporation (NASDAQ: COST)** with a **SELL** rating and a **12-month Price Target of $810.00**, representing **-26.2% price downside** (-25.7% total return including FY2027E regular dividends of $6.04/share) from the November 27, 2026 ex-dividend closing price of **$1,097.81**. Our thesis separates two realities that investors frequently conflate: **(1) Costco operates one of the widest, most durable competitive moats in global consumer retail**, and **(2) at 49.7x FY2027E GAAP EPS and 30.7x FY2027E EV/EBITDA in a 4.94% 10-Year Treasury environment, the equity prices in perfection with severe asymmetric multiple-compression risk**."
)

add_section_banner(doc, "Four Core Pillars of Our Investment View", level=2)
add_bullet_p(
    doc,
    "**Pillar 1 — Scale Economies Shared Fortress Remains Structurally Intact (5.0/5 Moat):** Costco's 11.09% merchandise gross margin (FY2026A) sits 650–1,400 bps below BJ's (17.6%), Kroger (23.9%), and Walmart (25.3%), while membership fees ($5,907M, +11.0% YoY) anchor 50.6% of consolidated EBIT ($11,685M). With 84.1M paid members, 50.3% Executive mix driving 75.2% of net sales, 92.3% U.S./Canada renewals, and 94.9% owned store buildings, we forecast healthy **+7.3% 5-year revenue CAGR** (reaching $432.0B by FY2031E) and **+47 bps EBIT margin expansion** to 4.33% [ASSUMPTION]."
)
add_bullet_p(
    doc,
    "**Pillar 2 — International Expansion & Digital Modernization Extend Multi-Decade Runway:** Other International ($42.8B revenue, +11.8% YoY, 4.51% EBIT margin) and Canada ($40.6B, 5.19% EBIT margin) out-earn the U.S. segment (3.48% EBIT margin) by +103 to +171 bps. With only 177 warehouses across 12 international countries (including just 7 in China, 3 in France, 5 in Spain, and 15 in Australia), Costco's ramp toward ~30 net new clubs annually (28 net in FY2027E) and +21% digitally-enabled comp growth provide a rare multi-decade organic reinvestment runway."
)
add_bullet_p(
    doc,
    "**Pillar 3 — Near-Term Free Cash Flow & Interest-Income Headwinds Clash with a 50x Multiple:** Management's FY2027E CapEx step-up to ~$7.5B (+16.6% YoY) temporarily moderates Levered FCF from $9.38B (FY2026A) to $7.64B (FY2027E, 1.56% forward FCF yield). Simultaneously, paying the $13.3B ($30/sh) special dividend on December 4, 2026 shrinks pro forma cash from $21.3B to ~$8.0B, cutting interest income by ~$350M–$450M pre-tax and holding FY2027E GAAP EPS growth to +6.4% ($22.09) [ASSUMPTION]—an awkward deceleration setup for a stock trading at ~50x forward earnings."
)
add_bullet_p(
    doc,
    "**Pillar 4 — Valuation Mean-Reversion Creates Asymmetric Downside Toward $810–$860 Entry Zone:** Every rigorous valuation lens points below $1,097.81. Strict Perpetuity DCF (9.11% WACC, 3.25% g) implies $393.18; Exit-Multiple DCF at a premium 26.0x FY31E EBITDA implies $939.08; Quality-Adjusted Comps at 26.5x FY27E EV/EBITDA and 38.0x FY27E P/E imply $946.72 and $839.36. Even our Bull Case ($992.77 on +9.1% 5Y sales CAGR and 30x exit multiple) offers -9.6% downside. We recommend patience until a pullback toward ~$810–$860 restores an attractive long-term compounding entry point."
)

add_chart(
    doc, "chart_05_membership_fee_profit_anchor.png",
    "Membership Fee Annuity ($B) & Share of Consolidated Operating Income (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks (filed Oct 7, 2026); Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_14_scenario_comparison_bear_base_bull.png",
    "Bear / Base / Bull 5-Year Financial & Valuation Scenario Comparison",
    "Internal Draft Model (COST_Financial_Model_2026-11-28.xlsx, Scenarios & Valuation Summary tabs) [ASSUMPTION]."
)

doc.add_page_break()

# ===========================================================================
# SECTION 2: COMPANY 101 (Verbatim Integration of Task 1 Research Document)
# ===========================================================================
add_section_banner(doc, "2. Company Overview & Industry Analysis (Company 101)", level=1)

t1_raw = TASK1_PATH.read_text(encoding="utf-8")
# Split Task 1 by major '## ' sections (1 through 9; Appendix B handles Data Sources with live hyperlinks)
t1_sections = re.split(r"(?m)^## ", t1_raw)
chart_injections = {
    "1. Company Overview": [
        ("chart_08_segment_margin_comparison.png", "FY2026A Geographic Segment Revenue vs. Operating Margin", "Costco FY2026 Form 10-K (Note 11 — Segment Reporting, filed Oct 7, 2026)."),
        ("chart_09_real_estate_ownership_mix.png", "Warehouse Real Estate Ownership Structure (Aug 30, 2026)", "Costco FY2026 Form 10-K (Item 2 — Properties, filed Oct 7, 2026)."),
    ],
    "5. Customers, Retention & Go-to-Market": [
        ("chart_07_member_and_executive_growth.png", "Paid Members vs. Executive Penetration Flywheel (FY22A–FY31E)", "Costco FY2024 & FY2026 Form 10-Ks (Item 1); Internal Draft Model [ASSUMPTION]."),
    ],
    "8. Market Opportunity (TAM / SAM / SOM)": [
        ("chart_06_warehouse_expansion_footprint.png", "Global Warehouse Fleet Expansion & Sales Density (FY22A–FY31E)", "Costco FY2024 & FY2026 Form 10-Ks (Item 2); Q4 FY26 Call Guidance; Internal Draft Model [ASSUMPTION]."),
    ],
}

for sec_block in t1_sections[1:]:
    first_line = sec_block.splitlines()[0].strip()
    if first_line.startswith("TABLE OF CONTENTS") or first_line.startswith("10. Data Sources"):
        continue
    body_md = "\n".join(sec_block.splitlines()[1:])
    add_section_banner(doc, f"2.{first_line}", level=2)
    render_markdown_section(doc, body_md)
    if first_line in chart_injections:
        for cf, ct, cs in chart_injections[first_line]:
            add_chart(doc, cf, ct, cs)

doc.add_page_break()

# ===========================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# ===========================================================================
add_section_banner(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", level=1)

add_section_banner(doc, "3.1 Historical Financial Performance (FY2022A–FY2026A)", level=2)
add_body_p(
    doc,
    "Across fiscal years 2022 through 2026 (verified directly from Costco's FY2024 and FY2026 Form 10-K filings), Costco compounded consolidated revenue at a **+7.5% 4-year CAGR**—from **$226,954M** in FY2022A to **$303,154M** in FY2026A—culminating in a standout **+10.1% FY2026A expansion** powered by +8% comparable sales (+7% ex-gas/ex-FX, driven by +5% average ticket and +3% shopping frequency), +21% digitally-enabled comp growth, and 25 net new warehouse openings. Membership fees outpaced merchandise sales at a **+8.7% 4-year CAGR** ($4,224M to $5,907M; +11.0% YoY in FY2026A) as the September 1, 2024 fee increase amortized through deferred revenue alongside steady Executive tier upgrades (44.2% to 50.3% of paid members)."
)
add_body_p(
    doc,
    "Profitability expanded steadily without violating Costco's member-value discipline. Merchandise gross margin rose +61 bps over four years from **10.48% (FY2022A)** to **11.09% (FY2026A)** (11.22% ex-gas inflation), reflecting higher Kirkland Signature penetration, supply-chain efficiency, and ancillary gasoline/pharmacy mix. Coupled with disciplined SG&A control (8.97% of total revenue / 9.15% of net sales in FY2026A), GAAP operating income climbed from **$7,793M (3.43% margin)** in FY2022A to **$11,685M (3.85% margin, +42 bps)** in FY2026A (+10.7% 4-year CAGR), while GAAP Diluted EPS compounded at **+12.1% annually** from **$13.14** to **$20.76**. Cash generation proved even stronger: Operating Cash Flow more than doubled from $7,392M (FY2022A) to **$15,817M (FY2026A)**, funding $6,435M of owned-warehouse CapEx while still delivering **$9,382M of Levered Free Cash Flow** (101.7% Net Income conversion)."
)

add_chart(
    doc, "chart_02_revenue_and_growth.png",
    "Consolidated Revenue ($B) & YoY Growth Trajectory (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_03_revenue_by_product_stacked_area.png",
    "Disaggregated Revenue Mix by Merchandise Category & Membership Fees (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks (Note 11); Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_04_revenue_by_geography_stacked_bar.png",
    "Total Revenue by Geographic Reportable Segment (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks (Note 11); Internal Draft Model [ASSUMPTION]."
)

# Income Statement Summary Table (FY22A-FY31E — split cleanly or 8 key years FY23A-FY30E + FY31E; let's show FY24A-FY31E = 8 cols!)
add_section_banner(doc, "3.2 Consolidated Income Statement Model (FY2024A–FY2031E)", level=2)
is_cols = list(range(5, 13))  # E..L = FY24A..FY31E
is_hdr = ["Income Statement ($M, except per share)"] + [ws_is.cell(4, c).value.replace("FY20", "FY") for c in is_cols]
is_rows = [
    ["Net Sales"] + [f_curr(ws_is.cell(7, c).value) for c in is_cols],
    ["Membership Fees"] + [f_curr(ws_is.cell(8, c).value) for c in is_cols],
    ["Total Consolidated Revenue"] + [f_curr(ws_is.cell(9, c).value) for c in is_cols],
    ["  YoY Revenue Growth (%)"] + [f_pct(ws_is.cell(10, c).value) for c in is_cols],
    ["Merchandise Costs (COGS)"] + [f_curr(ws_is.cell(11, c).value) for c in is_cols],
    ["Total Gross Profit (incl. Fees)"] + [f_curr(ws_is.cell(14, c).value) for c in is_cols],
    ["  Merchandise Gross Margin (% Sales)"] + [f_pct(ws_is.cell(13, c).value) for c in is_cols],
    ["SG&A Expenses (incl. D&A & SBC)"] + [f_curr(ws_is.cell(15, c).value) for c in is_cols],
    ["  SG&A % of Total Revenue"] + [f_pct(ws_is.cell(35, c).value) for c in is_cols],
    ["Operating Income (GAAP EBIT)"] + [f_curr(ws_is.cell(16, c).value) for c in is_cols],
    ["  GAAP Operating Margin (%)"] + [f_pct2(ws_is.cell(17, c).value) for c in is_cols],
    ["Memo: GAAP EBITDA (SBC Expensed)"] + [f_curr(ws_is.cell(19, c).value) for c in is_cols],
    ["  GAAP EBITDA Margin (%)"] + [f_pct2(ws_is.cell(20, c).value) for c in is_cols],
    ["Interest Expense"] + [f_curr(ws_is.cell(21, c).value) for c in is_cols],
    ["Interest Income & Other, Net"] + [f_curr(ws_is.cell(22, c).value) for c in is_cols],
    ["Income Before Income Taxes (EBT)"] + [f_curr(ws_is.cell(23, c).value) for c in is_cols],
    ["Provision for Income Taxes"] + [f_curr(ws_is.cell(24, c).value) for c in is_cols],
    ["Net Income Attributable to Costco"] + [f_curr(ws_is.cell(26, c).value) for c in is_cols],
    ["Weighted-Avg Diluted Shares (M)"] + [f"{ws_is.cell(29, c).value:.1f}" for c in is_cols],
    ["GAAP Diluted EPS ($)"] + [f_p(ws_is.cell(30, c).value) for c in is_cols],
    ["  Diluted EPS YoY Growth (%)"] + [f_pct(ws_is.cell(31, c).value) for c in is_cols],
    ["Regular / Special DPS ($)"] + [f"${ws_is.cell(32,c).value:.2f}/${ws_is.cell(33,c).value:.0f}" for c in is_cols],
]
add_styled_table(
    doc, is_hdr, is_rows,
    col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
    right_align_from=1, highlight_rows={2, 9, 17, 19},
    source_note="COST_Financial_Model_2026-11-28.xlsx (Income Statement tab). FY24A–FY26A per SEC Form 10-K; FY27E–FY31E Base Case [ASSUMPTION].",
    font_size=7.1
)

add_section_banner(doc, "3.3 Key Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]", level=2)
add_bullet_p(
    doc,
    "**Revenue & Unit Expansion (+7.3% Base 5Y CAGR):** Net sales grow +8.5% in FY2027E (anchored by +11.4% September and +11.1% October 2026 monthly sales prints, moderating gradually in 2H FY27) and taper smoothly to +6.5% by FY2031E. Net warehouse additions match management's FY2027E plan (28 net new = 33 openings less 5 relocations) before ramping to 30 net new clubs/year (reaching 1,087 global warehouses by FY2031E). Other International expands from 14.1% of revenue (FY2026A) to 16.5% (FY2031E), while Fresh Foods and Non-Foods gain modest category share [ASSUMPTION]."
)
add_bullet_p(
    doc,
    "**Membership Fees (+8.6% Base 5Y CAGR):** Paid members expand from 84.1M to 103.2M (+4.2% CAGR) as international club openings and entrance card-scanning drive sign-ups. Executive penetration rises steadily from 50.3% to 56.5%, and our Base Case incorporates the next historical 6–7 year North American fee increase in FY2031E (+11.5% YoY fee jump to $8,902M) [ASSUMPTION]."
)
add_bullet_p(
    doc,
    "**Gross Margin, SG&A & Operating Leverage (+47 bps EBIT Expansion):** Merchandise gross margin expands modestly from 11.09% (FY2026A) to 11.35% (FY2031E, +26 bps) on Kirkland Signature mix, fresh food scale, and emerging retail media—respecting Costco's cultural markup ceiling. SG&A edges down -12 bps from 8.97% to 8.85% of total revenue as sales leverage slightly offsets wage, healthcare, and general liability inflation. GAAP EBIT margin expands from 3.85% to 4.33%, and GAAP EBITDA margin reaches 5.27% (with SBC ~$1.0B–$1.3B strictly retained as a real operating expense) [ASSUMPTION]."
)
add_bullet_p(
    doc,
    "**CapEx, Negative Working Capital & Capital Allocation:** FY2027E CapEx models management's explicit ~$7.5B plan ($7,499M; 2.28% of revenue), tapering toward 1.85% ($7,993M) by FY2031E. Working capital maintains Costco's structural negative cash conversion cycle (4.8 DSO, 26.7 DIO, 31.2 DPO, 50.9% deferred membership fees), generating $1.3B–$1.6B/year in operating cash inflows. Financing cash flows explicitly model the **$13.3B ($30/sh) special dividend** paid December 4, 2026, retirement of $2,248M in May/June 2027 Senior Notes ($1.0B partial refinancing), 10% annual regular dividend growth, and ~$900M–$1,100M/year anti-dilutive buybacks under the November 2026 $4.0B reauthorization [ASSUMPTION]."
)

add_chart(
    doc, "chart_10_gross_and_operating_margins.png",
    "Gross Margin Cap, SG&A Discipline & Operating Margin Expansion (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_11_ebitda_and_eps_trajectory.png",
    "GAAP EBITDA ($B) & Diluted EPS ($) Compounding Path (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks; Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_12_fcf_and_capex_profile.png",
    "Operating Cash Flow, Owned-Warehouse CapEx Step-Up & Levered FCF (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks; Q4 FY26 Call CapEx Guide; Internal Draft Model [ASSUMPTION]."
)
add_chart(
    doc, "chart_13_cash_and_capital_returns.png",
    "Net-Cash Balance Sheet & Special Dividend Capital Returns (FY22A–FY31E)",
    "Costco FY2024 & FY2026 Form 10-Ks; Form 8-K (Nov 10, 2026); Internal Draft Model [ASSUMPTION]."
)

doc.add_page_break()

# ===========================================================================
# SECTION 4: VALUATION ANALYSIS (Integrated from Task 3 & Audited Excel Model)
# ===========================================================================
add_section_banner(doc, "4. Valuation Analysis & Price Target Reconciliation", level=1)

t3_raw = TASK3_PATH.read_text(encoding="utf-8")
t3_sections = re.split(r"(?m)^## ", t3_raw)
val_charts = {
    "2. Discounted Cash Flow (DCF) Valuation": [
        ("chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmaps: Perpetuity Growth & Exit Multiple Methods", "COST_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT grids; float-formatted)."),
    ],
    "3. Comparable Companies Analysis": [
        ("chart_18_peer_ev_ebitda_vs_margin.png", "Peer Valuation Scatter: EV/LTM EBITDA vs. Operating Margin (Nov 27, 2026)", "Yahoo Finance (yfinance) Nov 27, 2026; COST FY2026 Form 10-K & Internal Draft Model."),
        ("chart_19_peer_multiples_benchmark.png", "Comparable Company Multiples Benchmark: Forward P/E & EV/LTM EBITDA", "Yahoo Finance (yfinance) Nov 27, 2026; Internal Draft Model."),
    ],
    "4. Scenario Analysis (Bear / Base / Bull)": [
        ("chart_32_valuation_football_field.png", "Costco Wholesale (COST) — Valuation Football Field Summary", "COST_Financial_Model_2026-11-28.xlsx (Valuation Summary tab); Yahoo Finance Nov 27, 2026."),
    ],
}

for sec_block in t3_sections[1:]:
    first_line = sec_block.splitlines()[0].strip()
    body_md = "\n".join(sec_block.splitlines()[1:])
    add_section_banner(doc, f"4.{first_line}", level=2)
    render_markdown_section(doc, body_md)
    if first_line in val_charts:
        for cf, ct, cs in val_charts[first_line]:
            add_chart(doc, cf, ct, cs)

doc.add_page_break()

# ===========================================================================
# APPENDICES A, B & C (MANDATORY)
# ===========================================================================
add_section_banner(doc, "Appendix A: Extended Balance Sheet & Cash Flow Model Extracts", level=1)

# Cash Flow Summary Table (FY24A-FY31E)
cf_hdr = ["Cash Flow Statement Summary ($M)"] + [ws_cf.cell(4, c).value.replace("FY20", "FY") for c in is_cols]
cf_rows = [
    ["Net Income"] + [f_curr(ws_cf.cell(7, c).value) for c in is_cols],
    ["Depreciation & Amortization"] + [f_curr(ws_cf.cell(9, c).value) for c in is_cols],
    ["Stock-Based Compensation"] + [f_curr(ws_cf.cell(11, c).value) for c in is_cols],
    ["Working Capital & Other Non-Cash"] + [f_curr(sum(ws_cf.cell(r, c).value for r in (10,12,13,14,15,16,17))) for c in is_cols],
    ["Cash Provided by Operating Activities (CFO)"] + [f_curr(ws_cf.cell(18, c).value) for c in is_cols],
    ["Additions to Property & Equipment (CapEx)"] + [f_curr(ws_cf.cell(21, c).value) for c in is_cols],
    ["Cash Used in Investing Activities (CFI)"] + [f_curr(ws_cf.cell(24, c).value) for c in is_cols],
    ["Levered Free Cash Flow (CFO - CapEx)"] + [f_curr(ws_cf.cell(25, c).value) for c in is_cols],
    ["Cash Dividends Paid (Regular + Special)"] + [f_curr(ws_cf.cell(32, c).value) for c in is_cols],
    ["Common Stock Repurchases"] + [f_curr(ws_cf.cell(31, c).value) for c in is_cols],
    ["Net Debt Issuance / (Repayment) & Other CFF"] + [f_curr(sum(ws_cf.cell(r, c).value for r in (28,29,30,33))) for c in is_cols],
    ["Cash Used in Financing Activities (CFF)"] + [f_curr(ws_cf.cell(34, c).value) for c in is_cols],
    ["Ending Cash & Cash Equivalents"] + [f_curr(ws_cf.cell(37, c).value) for c in is_cols],
]
add_styled_table(
    doc, cf_hdr, cf_rows,
    col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
    right_align_from=1, highlight_rows={4, 7, 12},
    source_note="COST_Financial_Model_2026-11-28.xlsx (Cash Flow Statement tab). FY27E reflects -$13.3B ($30/sh) special dividend.",
    font_size=7.1
)

# Balance Sheet Summary Table (FY24A-FY31E)
bs_hdr = ["Balance Sheet & Credit Diagnostics ($M)"] + [ws_bs.cell(4, c).value.replace("FY20", "FY") for c in is_cols]
bs_rows = [
    ["Cash & Cash Equivalents"] + [f_curr(ws_bs.cell(7, c).value) for c in is_cols],
    ["Short-Term Investments"] + [f_curr(ws_bs.cell(8, c).value) for c in is_cols],
    ["Merchandise Inventories"] + [f_curr(ws_bs.cell(10, c).value) for c in is_cols],
    ["Total Current Assets"] + [f_curr(ws_bs.cell(12, c).value) for c in is_cols],
    ["Property & Equipment, Net"] + [f_curr(ws_bs.cell(14, c).value) for c in is_cols],
    ["TOTAL ASSETS"] + [f_curr(ws_bs.cell(18, c).value) for c in is_cols],
    ["Accounts Payable"] + [f_curr(ws_bs.cell(21, c).value) for c in is_cols],
    ["Deferred Membership Fees"] + [f_curr(ws_bs.cell(24, c).value) for c in is_cols],
    ["Total Current Liabilities"] + [f_curr(ws_bs.cell(27, c).value) for c in is_cols],
    ["Long-Term Debt (excl. Current)"] + [f_curr(ws_bs.cell(29, c).value) for c in is_cols],
    ["TOTAL LIABILITIES"] + [f_curr(ws_bs.cell(33, c).value) for c in is_cols],
    ["TOTAL SHAREHOLDERS' EQUITY"] + [f_curr(ws_bs.cell(40, c).value) for c in is_cols],
    ["Balance Check (Assets - L - E = 0)"] + [f"${ws_bs.cell(42, c).value:.2f}" for c in is_cols],
    ["Total Gross Debt (Notes + Fin. Leases)"] + [f_curr(ws_bs.cell(47, c).value) for c in is_cols],
    ["ROIC (NOPAT / Avg Invested Capital)"] + [f_pct(ws_bs.cell(49, c).value) for c in is_cols],
]
add_styled_table(
    doc, bs_hdr, bs_rows,
    col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
    right_align_from=1, highlight_rows={5, 11, 12},
    source_note="COST_Financial_Model_2026-11-28.xlsx (Balance Sheet tab). Balance Check = $0.00 across all 10 historical and forecast years.",
    font_size=7.1
)

# Appendix B: Data Sources & References (with clickable external hyperlinks!)
add_section_banner(doc, "Appendix B: Data Sources & Primary References", level=1)
refs = [
    ("SEC Filing (Primary)", "Costco Wholesale Corporation FY2026 Form 10-K (52 Weeks Ended August 30, 2026) — Filed October 7, 2026",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983226000093/cost-20260830.htm"),
    ("SEC Filing (Primary)", "Costco Wholesale Corporation FY2024 Form 10-K (FY2022–FY2024 Historicals) — Filed October 9, 2024",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983224000049/cost-20240901.htm"),
    ("SEC Filing (Primary)", "Costco Wholesale Corporation 2025 Definitive Proxy Statement (Form DEF 14A) — Filed December 4, 2025",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983225000159/cost-20251204.htm"),
    ("SEC Filing (Primary)", "Form 8-K & Exhibit 99.1: $30.00/Share Special Cash Dividend & $4.0B Repurchase Program — Filed November 10, 2026",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983226000134/costex9918-k111026.htm"),
    ("SEC Filing (Primary)", "Form 8-K: Q4 & Fiscal Year 2026 Operating Results Release — Filed September 24, 2026",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983226000084/costex9918-k92426.htm"),
    ("SEC Filing (Primary)", "Form 8-K: FY2027 Executive Bonus Plan — Filed October 16, 2026",
     "https://www.sec.gov/Archives/edgar/data/909832/000090983226000100/cost-20261013.htm"),
    ("SEC XBRL Data", "SEC EDGAR XBRL CompanyFacts API (CIK 0000909832) — Retrieved November 28, 2026",
     "https://data.sec.gov/api/xbrl/companyfacts/CIK0000909832.json"),
    ("Earnings Transcript", "Costco (COST) Q4 FY2026 Earnings Call Transcript (Ron Vachris, Gary Millerchip) — September 24, 2026",
     "https://www.fool.com/earnings/call-transcripts/2026/09/29/costco-cost-q4-2026-earnings-call-transcript/"),
    ("Company IR", "Costco Investor Relations: September & October 2026 Monthly Sales Results & Q1 FY2027 Calendar",
     "https://investor.costco.com/overview/default.aspx"),
]
for cat, label, url in refs:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.15)
    p.paragraph_format.space_after = Pt(3)
    rc = p.add_run(f"[{cat}] ")
    rc.font.name = "Calibri"; rc.font.size = Pt(8.8); rc.bold = True; rc.font.color.rgb = RGB_NAVY
    add_hyperlink(p, label, url)

add_body_p(
    doc,
    "**Market & Peer Data:** NASDAQ closing prices, 5-year historical return series, 52-week ranges, 5-year monthly betas, 10-Year U.S. Treasury yield (`^TNX = 4.936%`), and comparable company LTM/forward metrics (WMT, BJ, PSMT, TGT, KR, DG, DLTR, AMZN) retrieved via Yahoo Finance (`yfinance`) as of November 27, 2026 market close. Institutional consensus data feeds (FactSet, Bloomberg, S&P Capital IQ) require separate subscriptions where referenced.",
    font_size=8.8
)

# Appendix C: Mandatory Disclosures & Important Disclaimers
add_section_banner(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
add_body_p(
    doc,
    "**DRAFT STATUS NOTICE:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is strictly prohibited from external publication, client distribution, or automated trading execution prior to human analyst verification.",
    font_size=8.8
)
add_body_p(
    doc,
    "**NOT INVESTMENT ADVICE:** This internal draft does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy, sell, or hold any security, including shares of Costco Wholesale Corporation (NASDAQ: COST) or any comparable issuer discussed herein. Investing in public equities involves material risk of capital loss.",
    font_size=8.8
)
add_body_p(
    doc,
    "**DATA INTEGRITY, GAAP/NON-GAAP SEPARATION & ASSUMPTIONS:** All historical financial statements are extracted from primary SEC EDGAR filings cited in Appendix B on a U.S. GAAP basis. Stock-Based Compensation ($924M in FY2026A) is treated as a real economic expense in GAAP EBIT, GAAP EBITDA, and Unlevered Free Cash Flow (never added back). All forward financial projections, WACC inputs, terminal growth rates, exit multiples, peer quality premiums, and market-sizing figures represent illustrative internal draft estimates tagged [ASSUMPTION] subject to analyst sign-off. Any unverified figure would be explicitly tagged [UNSOURCED].",
    font_size=8.8
)
add_body_p(
    doc,
    "**RATING DEFINITIONS (STANDARDIZED):** Buy = 12-month expected total return >= +15.0%; Hold = 12-month expected total return between -10.0% and +15.0%; Sell = 12-month expected total return <= -10.0%. Target price methodology blends Perpetuity Growth DCF (20%), Exit EV/EBITDA Multiple DCF (40%), Quality-Adjusted NTM EV/EBITDA Comps (20%), and Quality-Adjusted NTM P/E Comps (20%).",
    font_size=8.8
)

# Mandatory Analyst Sign-Off Block
sign_rows = [
    ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Verification"],
    ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending Approval"],
    ["Draft Staging Date", "November 28, 2026 ([DATE])", "DRAFT — INTERNAL ONLY"],
]
add_styled_table(
    doc, ["Review Role", "Assigned Reviewer / Placeholder", "Approval Status"],
    sign_rows, col_widths=[2.0, 3.0, 2.0], right_align_from=3, highlight_rows={2}, font_size=8.5
)

OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes, {FIG_COUNTER - 1} figures embedded)")
