#!/usr/bin/env python3
"""
Verizon Communications Inc. (NYSE: VZ) — Task 5 Institutional DOCX Report Assembler
Programmatically assembles research/companies/VZ/reports/VZ_Initiation_Report_2026-11-30.docx
from Task 1 prose, Task 2/3 cached Excel model tables, Task 4 300 DPI PNG charts, and mandatory appendices.
"""

import json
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
COMP_DIR = REPO_ROOT / "research/companies/VZ"
DATA_DIR = COMP_DIR / "data"
XLSX_PATH = COMP_DIR / "models/VZ_Financial_Model_2026-11-30.xlsx"
RES_MD = COMP_DIR / "reports/VZ_Research_Document_2026-11-30.md"
VAL_MD = COMP_DIR / "reports/VZ_Valuation_Analysis_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/VZ_Initiation_Report_2026-11-30.docx"

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_sc = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comps = wb["Comparable Companies"]
ws_val = wb["Valuation Summary"]

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
PALE_HEX = "F2F2F2"
TOT_HEX = "BDD7EE"
RED_HEX = "C00000"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GRAY_RGB = RGBColor(0x59, 0x59, 0x59)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)

doc = Document()

# Page setup: Letter, 0.75" left/right, 0.75" top/bottom -> 7.0" printable width (charts <= 6.0"!)
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.70)
    sec.bottom_margin = Inches(0.70)
    sec.different_first_page_header_footer = True

# Base Normal style: Calibri 9.5pt
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(9.5)
normal.font.color.rgb = DARK_RGB
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.12

# Heading styles
for lvl, sz, sp_b, sp_a in [(1, 14, 10, 4), (2, 11.5, 8, 3), (3, 10, 6, 2)]:
    st = doc.styles[f"Heading {lvl}"]
    st.font.name = "Calibri"
    st.font.size = Pt(sz)
    st.font.bold = True
    st.font.color.rgb = NAVY_RGB
    st.paragraph_format.space_before = Pt(sp_b)
    st.paragraph_format.space_after = Pt(sp_a)
    st.paragraph_format.keep_with_next = True

# ── XML HELPERS ──────────────────────────────────────────────────────────────
def set_cell_shading(cell, hex_color):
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

def set_table_borders(table, border_color="BFBFBF"):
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

def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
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

# Running Header & Footer (Pages 2+) + First Page Footer
sec0 = doc.sections[0]
hdr = sec0.header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hrun = hp.add_run("VERIZON COMMUNICATIONS INC. (NYSE: VZ)  |  INITIATING COVERAGE  |  DRAFT — FOR INTERNAL ANALYST REVIEW ONLY")
hrun.font.name = "Calibri"
hrun.font.size = Pt(8)
hrun.font.color.rgb = GRAY_RGB

for ftr in (sec0.footer, sec0.first_page_footer):
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(8)
    fr1.font.color.rgb = GRAY_RGB
    fr_pg = fp.add_run()
    fr_pg.font.name = "Calibri"
    fr_pg.font.size = Pt(8)
    fr_pg.font.color.rgb = GRAY_RGB
    add_field(fr_pg, "PAGE")
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(8)
    fr2.font.color.rgb = GRAY_RGB
    fr_num = fp.add_run()
    fr_num.font.name = "Calibri"
    fr_num.font.size = Pt(8)
    fr_num.font.color.rgb = GRAY_RGB
    add_field(fr_num, "NUMPAGES")

# ── CONTENT HELPERS (Zero raw markdown syntax!) ──────────────────────────────
fig_counter = 0
def add_chart(fname, title, source, width_in=5.9):
    global fig_counter
    fig_counter += 1
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(f"Figure {fig_counter}: {title}")
    r.bold = True
    r.font.size = Pt(9.5)
    r.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHART_DIR / fname), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    sr = p_src.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.size = Pt(8)
    sr.font.color.rgb = GRAY_RGB

def add_rich_runs(paragraph, text, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, `code`, and [text](url) cleanly into Word runs — ZERO raw markdown!"""
    token_re = re.compile(r"(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].replace("`", "").replace("**", "")
            r = paragraph.add_run(chunk)
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(paragraph, lbl.replace("`", "").replace("**", ""), url)
        elif tok.startswith("**") and tok.endswith("**"):
            r = paragraph.add_run(tok[2:-2].replace("`", "").replace("**", ""))
            r.bold = True
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = paragraph.add_run(tok[1:-1].replace("`", "").replace("**", ""))
            r.italic = True
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("`") and tok.endswith("`"):
            r = paragraph.add_run(tok[1:-1].replace("`", "").replace("**", ""))
            r.font.size = Pt(base_size)
            r.font.color.rgb = NAVY_RGB
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("`", "").replace("**", "")
        r = paragraph.add_run(tail)
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def add_para(text, space_after=4, bold=False, italic=False, size=9.5, color=DARK_RGB):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if bold or italic:
        r = p.add_run(text.replace("**", "").replace("`", ""))
        r.bold = bold
        r.italic = italic
        r.font.size = Pt(size)
        r.font.color.rgb = color
    else:
        add_rich_runs(p, text, base_size=size, base_color=color)
    return p

def add_bullet(text, prefix_char="• "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_after = Pt(3)
    pr = p.add_run(prefix_char)
    pr.bold = True
    pr.font.size = Pt(9.5)
    pr.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=9.5)
    return p

def add_styled_table(headers, rows, col_widths=None, bold_rows=None, total_rows=None, caption=None, source=None, font_sz=8.2):
    bold_rows = set(bold_rows or [])
    total_rows = set(total_rows or [])
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.bold = True
        rc.font.size = Pt(9.5)
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header Row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.bold = True
        r.font.size = Pt(font_sz)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    for i, row_vals in enumerate(rows):
        row = tbl.rows[1 + i]
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = TOT_HEX if is_tot else (SUB_HEX if i in bold_rows else (PALE_HEX if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.bold = is_bld
            r.font.size = Pt(font_sz)
            r.font.color.rgb = NAVY_RGB if is_tot else DARK_RGB
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.size = Pt(7.8)
        rs.font.color.rgb = GRAY_RGB

def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"

def fmt_p(v):
    if v is None: return "—"
    return f"{v*100:.1f}%"

def fmt_d(v):
    if v is None: return "—"
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"

# Parse Markdown sections cleanly from Task 1 Research Document
def parse_md_sections(md_path):
    txt = md_path.read_text(encoding="utf-8")
    sections = {}
    cur = None
    buf = []
    for line in txt.splitlines():
        m = re.match(r"^##\s+(\d+)\.\s+(.+)$", line.strip())
        if m:
            if cur is not None:
                sections[cur] = "\n".join(buf).strip()
            cur = m.group(1) + ". " + m.group(2).strip()
            buf = []
        elif cur is not None:
            buf.append(line)
    if cur is not None:
        sections[cur] = "\n".join(buf).strip()
    return sections

def render_md_block(md_text):
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            doc.add_heading(ln[4:].strip().replace("`", "").replace("**", ""), level=3)
            i += 1
            continue
        # Pipe Table
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-|]+\|$", lines[i+1].strip()):
            hdrs = [x.strip().replace("`", "").replace("**", "") for x in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([x.strip().replace("`", "").replace("**", "").strip("*") for x in lines[i].strip("|").split("|")])
                i += 1
            add_styled_table(hdrs, trows, font_sz=8.0)
            continue
        # Bullet or numbered list
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet(ln[2:].strip())
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.+)$", ln)
        if m_num:
            add_bullet(m_num.group(2).strip(), prefix_char=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Normal paragraph
        add_para(ln)
        i += 1

# ═════════════════════════════════════════════════════════════════════════════
# PAGE 1: INITIATING COVERAGE COVER & EXECUTIVE TEAR SHEET
# ═════════════════════════════════════════════════════════════════════════════
# Draft Banner
bnr_tbl = doc.add_table(rows=1, cols=1)
bnr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
bc = bnr_tbl.rows[0].cells[0]
bc.width = Inches(7.0)
set_cell_shading(bc, RED_HEX)
set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
bp = bc.paragraphs[0]
bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_before = Pt(0)
bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
br.bold = True
br.font.size = Pt(9.5)
br.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

# Header Bar: INITIATING COVERAGE
hdr_tbl = doc.add_table(rows=1, cols=2)
hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
c_left, c_right = hdr_tbl.rows[0].cells
c_left.width = Inches(4.7)
c_right.width = Inches(2.3)
set_cell_shading(c_left, NAVY_HEX)
set_cell_shading(c_right, NAVY_HEX)
set_cell_margins(c_left, top=70, bottom=70, left=100, right=60)
set_cell_margins(c_right, top=70, bottom=70, left=60, right=100)

p1 = c_left.paragraphs[0]
p1.paragraph_format.space_after = Pt(1)
r_tag = p1.add_run("INITIATING COVERAGE  |  U.S. TELECOM SERVICES\n")
r_tag.bold = True
r_tag.font.size = Pt(8.5)
r_tag.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_co = p1.add_run("Verizon Communications Inc. (NYSE: VZ)\n")
r_co.bold = True
r_co.font.size = Pt(16)
r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
r_sub = p1.add_run("The Schulman Turnaround & $20B Frontier Convergence Inflection; Deep Value with 6.0% Yield Floor")
r_sub.italic = True
r_sub.font.size = Pt(9)
r_sub.font.color.rgb = RGBColor(0xE8, 0xF1, 0xFA)

p2 = c_right.paragraphs[0]
p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
p2.paragraph_format.space_after = Pt(1)
r_rat = p2.add_run("RATING: BUY\n")
r_rat.bold = True
r_rat.font.size = Pt(15)
r_rat.font.color.rgb = RGBColor(0x90, 0xEE, 0x90)
r_tgt = p2.add_run("12M Target: $65.00 (+37.6%)\n")
r_tgt.bold = True
r_tgt.font.size = Pt(10.5)
r_tgt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
r_tot = p2.add_run("Total Return: +43.6% (incl. 5.99% Div)\n")
r_tot.font.size = Pt(8.5)
r_tot.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_dt = p2.add_run("Date: 2026-11-30 | [ANALYST NAME — REVIEW REQUIRED]")
r_dt.font.size = Pt(7.5)
r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

# Compact Market Snapshot Ribbon (Row 1 = Headers, Row 2 = Values — sleek & unambiguous!)
snap_tbl = doc.add_table(rows=2, cols=6)
snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(snap_tbl)
snap_hdrs = ["Current Share Price", "12M Price Target", "Implied Return", "52-Week Range", "Market Cap", "Enterprise Value"]
snap_vals = ["$47.25", "$65.00", "+37.6% (+43.6% Tot)", "$38.68 – $51.68", "$196.0B", "$358.3B"]
snap_w = [1.15, 1.05, 1.35, 1.25, 1.05, 1.15]
for ci in range(6):
    c_h = snap_tbl.rows[0].cells[ci]
    c_h.width = Inches(snap_w[ci])
    set_cell_shading(c_h, SUB_HEX)
    set_cell_margins(c_h, top=25, bottom=25, left=35, right=35)
    ph = c_h.paragraphs[0]
    ph.paragraph_format.space_after = Pt(0)
    ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = ph.add_run(snap_hdrs[ci])
    rh.bold = True
    rh.font.size = Pt(7.8)
    rh.font.color.rgb = DARK_RGB

    c_v = snap_tbl.rows[1].cells[ci]
    c_v.width = Inches(snap_w[ci])
    set_cell_shading(c_v, "FFFFFF")
    set_cell_margins(c_v, top=28, bottom=28, left=35, right=35)
    pv = c_v.paragraphs[0]
    pv.paragraph_format.space_after = Pt(0)
    pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rv = pv.add_run(snap_vals[ci])
    rv.bold = True
    rv.font.size = Pt(8.8)
    rv.font.color.rgb = NAVY_RGB

# Figure 1 Stock Chart on Page 1 (compact height so entire Page 1 + 10-row summary table fit on 1 dense page!)
p_f1 = doc.add_paragraph()
p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_f1.paragraph_format.space_before = Pt(3)
p_f1.paragraph_format.space_after = Pt(1)
p_f1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.55))
fig_counter = 1
p_f1c = doc.add_paragraph()
p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_f1c.paragraph_format.space_after = Pt(2)
rf1 = p_f1c.add_run("Figure 1: Verizon (NYSE: VZ) 5-Year Stock Price Performance vs. S&P 500 & $65.00 Target. Source: Yahoo Finance (2026-11-30).")
rf1.italic = True
rf1.font.size = Pt(7.2)
rf1.font.color.rgb = GRAY_RGB

# 4 Quantified Square Bullets (Page 1)
p1_bullets = [
    "**Initiating Coverage at BUY with $65.00 Target (+37.6% Price / +43.6% Total Return):** At $47.25 (7.4x LTM GAAP EBITDA / 6.8x Adj. EBITDA / 9.2x FY27E Adj. P/E / 11.5% FY26E FCF yield / 5.99% dividend yield), Verizon is mispriced despite a decisive 2026 turnaround. Our blended $65.00 target ($64.67 raw: 50% DCF $71.15, 25% EV/EBITDA $61.78, 25% Fwd P/E $54.58) aligns exactly with our 20/60/20 probability-weighted value ($64.65).",
    "**Schulman Operational Reset Is Delivering:** Appointed Oct 2025 (extended through Dec 2028), CEO Dan Schulman and Consumer CEO Alfonso Villanueva eliminated >13,000 roles, cut promo acquisition costs 41% YoY and retention costs 30% YoY, yet delivered 406k Q3 2026 postpaid phone net adds (+820% YoY, best Q3 in 5 years) and a record 40.2% Adj. EBITDA margin ($13.80B), lifting FY26 guidance (1.1M–1.2M phone adds; $22.44B–$22.54B FCF).",
    "**Frontier ($20B, Closed Jan 20, 2026) Unlocks Fiber Convergence:** Expanding owned fiber across 31 states & D.C. lifts passings past 32M by YE26 (targeting 40M–50M) and pushed broadband subs +33.5% YoY to 17.44M (11.07M fiber + 6.37M FWA). Converged households cut churn 40%–50%, with integration tracking ahead of plan toward >$1.0B run-rate cost synergies by 2028.",
    "**Self-Funded Capital Return & Deleveraging:** FY26E–FY30E Management FCF ($22.6B–$26.6B) funds the growing $11.75B+ dividend (20 consecutive hikes, >1.9x coverage) and $26.0B in cumulative buybacks ($4.5B FY26E under $25B auth) while cutting Net Unsecured Leverage from 2.34x (Q3 26) to 2.01x (FY28E) and 1.70x (FY30E). Bear Case ($43.70) cushions downside via the 6.0% yield.",
]
for b in p1_bullets:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.16)
    p.paragraph_format.first_line_indent = Inches(-0.12)
    p.paragraph_format.space_after = Pt(1.8)
    p.paragraph_format.line_spacing = 1.03
    r0 = p.add_run("■ ")
    r0.bold = True
    r0.font.size = Pt(7.8)
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, b, base_size=7.8)

# Page 1 Financial Summary Table (FY23A–FY28E directly from Excel — compact padding so all 10 rows fit Page 1!)
p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
p1_hdrs = ["Financial Summary ($M, except per-share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
p1_rows = [
    ["Total Operating Revenue"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
    ["  YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
    ["GAAP Operating EBITDA (EBIT + D&A)"] + [fmt_m(ws_is.cell(17, c).value) for c in p1_cols],
    ["Consolidated Adjusted EBITDA (Non-GAAP)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
    ["  Adjusted EBITDA Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in p1_cols],
    ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is.cell(36, c).value) for c in p1_cols],
    ["Non-GAAP Adjusted Diluted EPS ($)"] + [fmt_d(ws_is.cell(37, c).value) for c in p1_cols],
    ["Management Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(30, c).value) for c in p1_cols],
    ["Dividends Declared Per Share ($)"] + [fmt_d(ws_is.cell(38, c).value) for c in p1_cols],
    ["Net Unsecured Debt / Adj. EBITDA (x)"] + [f"{ws_bs.cell(51, c).value:.2f}x" for c in p1_cols],
]
add_styled_table(p1_hdrs, p1_rows, col_widths=[2.5, 0.75, 0.75, 0.75, 0.75, 0.75, 0.75],
                 bold_rows=[0, 3, 6, 7], font_sz=7.4,
                 source="Verizon Form 10-K/10-Q Filings (FY23A-FY25A), Equity Research Estimates [ASSUMPTION] (FY26E-FY28E).")
# Tighten Page 1 summary table cell top/bottom padding to 16 dxa so all 10 rows stay firmly on Page 1
for row in doc.tables[-1].rows:
    for cell in row.cells:
        set_cell_margins(cell, top=16, bottom=16, left=45, right=45)

# ═════════════════════════════════════════════════════════════════════════════
# PAGE 2: TABLE OF CONTENTS
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("TABLE OF CONTENTS", level=1)
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"
r_toc.font.size = Pt(10)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
add_para("Note: Page numbers reflect automated Word/LibreOffice field updates upon rendering. All figures are staged as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE).", italic=True, size=8.5, color=GRAY_RGB)

# ═════════════════════════════════════════════════════════════════════════════
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("1. INVESTMENT THESIS & KEY RISKS", level=1)

add_para(
    "We initiate coverage of **Verizon Communications Inc. (NYSE: VZ)** with a **BUY** rating and a **12-Month Price Target of $65.00** (unrounded blended target: **$64.67**), representing **+37.6% implied price appreciation** from the November 30, 2026 NYSE closing price of **$47.25** and **+43.6% implied total return** inclusive of Verizon's **5.99% cash dividend yield** ($2.83 annualized). Following five years of underperformance triggered by peak 5G C-Band spectrum spending ($52.9B in 2021), intense promotional subsidies, and enterprise wireline erosion, Verizon has crossed a decisive structural inflection point in 2026. Yet equity markets continue to price VZ near trough multiples (**7.4x LTM GAAP Operating EBITDA**, **6.8x LTM Adjusted EBITDA**, **9.2x FY2027E Adjusted EPS**, and an **11.5% FY2026E FCF yield**)—creating a compelling risk-adjusted entry point with asymmetric upside."
)

doc.add_heading("1.1 Four Core Investment Thesis Pillars", level=2)
pillars = [
    "**Pillar 1 — The Dan Schulman Commercial & Cost Turnaround Is Producing Verifiable Inflection:** Appointed Chief Executive Officer in October 2025 (and extended through December 2028 in July 2026) alongside Consumer Group CEO and Chief Transformation Officer Alfonso Villanueva, management moved aggressively to fix Verizon's bloated cost base and subsidy-dependent go-to-market model. Verizon eliminated over 13,000 roles in Q4 2025, announced the divestiture/franchising of 274 company-owned retail stores in July 2026, targeted $5.0 billion in 2026 operating efficiencies, and cut promotional acquisition costs by 41% YoY and retention costs by 30% YoY in Q3 2026. Crucially, cost discipline did not impair subscriber momentum: Verizon delivered **406,000 postpaid phone net additions in Q3 2026 (+820% YoY, best Q3 in 5 years)**, raised FY2026 postpaid phone guidance to **1.1M–1.2M** (>3x FY2025), and achieved an all-time record **40.2% Consolidated Adjusted EBITDA margin** ($13.80B, +8.0% YoY).",
    "**Pillar 2 — The $20B Frontier Communications Acquisition Unlocks National Fiber-Wireless Convergence:** Closing on January 20, 2026, the all-cash Frontier acquisition instantly expanded Verizon's owned fiber footprint to **31 U.S. states and Washington, D.C.**—tracking past **32 million fiber passings by YE2026** toward a medium-term goal of **40M–50M passings**. Combined broadband subscribers jumped +33.5% YoY to **17.44 million** as of Q3 2026 (**11.07M fiber + 6.37M 5G FWA**), with >55% of new fiber customers opting for 1-Gigabit+ tiers. Because Frontier's 25-state footprint had zero geographic overlap with Northeast Fios—and converged fiber+wireless households experience **40%–50% lower churn**—Verizon gains a multi-year cross-sell runway while management tracks ahead of schedule toward **>$1.0 billion in run-rate Frontier cost synergies by 2028**.",
    "**Pillar 3 — Self-Funded Cash Flow Harvest Drives 6.0% Dividend, $25B Buyback & Deleveraging:** With nationwide C-Band 5G deployment largely complete, capital expenditures have normalized from $23.1B (FY2022) to **$16.0B–$16.5B in FY2026E** (inclusive of success-based **AI Connect** fiber investments), driving raised FY2026E Management Free Cash Flow guidance of **$22.44B–$22.54B (+12% YoY)** (our Base Case: $22.62B, expanding to $26.59B by FY2030E). Even after paying **$11.75B+ in annual dividends** (20 consecutive years of hikes, ~52% FCF payout) and executing **$26.0B of cumulative FY2026E–FY2030E share repurchases** ($4.5B FY26E under the $25B authorization), Verizon reduces **Net Unsecured Debt / Adjusted EBITDA from 2.34x (Q3 2026) to 2.01x (FY2028E) and 1.70x (FY2030E)**.",
    "**Pillar 4 — Deep Margin of Safety & Peer Re-Rating Optionality:** Every single cell in our 5×5 DCF WACC × Terminal Growth sensitivity grid (even 8.41% WACC and 1.00% terminal growth, which yields $50.24/sh) exceeds today's $47.25 share price—even AFTER explicitly expensing Stock-Based Compensation (~$1.05B/yr) and deducting $2.0B/yr ($4.5B FY26E) in recurring wireless spectrum replenishment CapEx! Meanwhile, closing Verizon's valuation discount to global telecom peers (7.64x median EV/EBITDA; 10.60x median Forward P/E) supports $55–$62/sh on pure trading multiples alone, while our stressed Bear Case ($43.70/sh blended) caps total 12-month downside near breakeven (-0.9%) thanks to the 6.0% cash yield.",
]
for pil in pillars:
    add_bullet(pil, prefix_char="■ ")

# Key Thesis Monitoring Matrix
add_styled_table(
    ["Thesis Pillar", "Bullish Confirmation Signposts", "Disconfirming Evidence (Thesis-Break Triggers)"],
    [
        ["Commercial Turnaround", "FY26 postpaid phone adds >=1.15M; Consumer churn <=0.87%; promo spend disciplined", "Postpaid phone adds fall <500k/yr or upgrade subsidies spike >3.5% upgrade rate"],
        ["Frontier Convergence", "Fiber passings >32M YE26 & >35.5M YE27; >$1.0B run-rate synergies on track", "Billing migration churn spikes, fiber CapEx >$18.5B/yr, or cross-sell stalls"],
        ["Margin & VBG Purification", "FY27E GAAP EBITDA margin expands >=38.5%; BT international JV closes cleanly", "SG&A stays >23.0% of revenue or domestic VBG wireline decline accelerates >10%"],
        ["Capital Return & Credit", "Net Unsecured Leverage <=2.20x in FY27E while executing $4.5B–$5.0B buybacks", "Leverage rises >2.50x, rating downgrade to BBB-/BBB flat, or buyback halt"],
    ],
    col_widths=[1.4, 2.8, 2.8],
    caption="Table 1: Investment Thesis Signposts & Disconfirming Evidence Framework",
    source="Equity Research Synthesis based on Q3 2026 Form 10-Q/8-K & Financial Model [ASSUMPTION]."
)

# Pull Section 9 Risk Assessment from Task 1 directly here too (balanced bull/bear objectivity upfront!)
res_secs = parse_md_sections(RES_MD)
doc.add_heading("1.2 Balanced Risk Assessment (12 Risks Across Four Categories)", level=2)
render_md_block(res_secs["9. RISK ASSESSMENT"])

# ═════════════════════════════════════════════════════════════════════════════
# SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("2. COMPANY 101: BUSINESS, LEADERSHIP, INDUSTRY & COMPETITION", level=1)

c101_map = [
    ("1. COMPANY OVERVIEW", "2.1 Company Overview", [("chart_03_revenue_by_segment_stacked_area.png", "Revenue by Reportable Segment — VCG vs. VBG vs. Corporate (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")]),
    ("2. COMPANY HISTORY", "2.2 Company History & Strategic Evolution", []),
    ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", []),
    ("4. PRODUCTS & SERVICES", "2.4 Products & Services Portfolio", [
        ("chart_07_broadband_convergence_subs.png", "Broadband Convergence Engine: Fiber (Fios + Frontier) & 5G FWA Connections (FY22A–FY30E)", "Verizon Q3 2026 Form 8-K & Model Projections [ASSUMPTION]."),
        ("chart_09_wireless_postpaid_churn_and_phones.png", "Wireless Retail Postpaid Phone Base & Monthly Postpaid Churn Trajectory (FY22A–FY30E)", "Verizon Q3 2026 Form 8-K & Model Projections [ASSUMPTION]."),
    ]),
    ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers & Go-to-Market Transformation", []),
    ("6. INDUSTRY OVERVIEW", "2.6 U.S. Telecommunications Industry Overview", []),
    ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", []),
    ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Fiber TAM", [
        ("chart_08_fiber_passings_trajectory.png", "Owned Fiber Passings Expansion Toward 40M–50M Medium-Term Target (FY22A–FY30E)", "Verizon Q3 2026 Form 8-K & Model Projections [ASSUMPTION]."),
    ]),
]

for key, heading, charts_to_add in c101_map:
    doc.add_heading(heading, level=2)
    render_md_block(res_secs[key])
    for fn, ttl, src in charts_to_add:
        add_chart(fn, ttl, src)

# ═════════════════════════════════════════════════════════════════════════════
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

doc.add_heading("3.1 Historical Financial Performance & Q3 2026 Inflection", level=2)
add_para(
    "Between FY2022 and FY2025, Verizon navigated the most capital-intensive investment cycle in its modern history alongside heightened domestic wireless competition. Consolidated operating revenue dipped 2.1% in FY2023 to **$133,974M** as wireless upgrade volumes slowed, before recovering +0.6% in FY2024 (**$134,788M**) and +2.5% in FY2025 (**$138,191M**). More importantly, recurring **Service Revenues and Other** expanded consistently from $109,625M (FY2022) to $112,721M (FY2025) and reached **$115,368M on an LTM Q3 2026 basis** (+3.1% YoY in 9M 2026, accelerating to +3.5% YoY in Q3 2026 as Frontier fiber revenue entered the consolidation on January 20, 2026). Concurrently, low-margin **Wireless Equipment Revenues** contracted 8.4% YoY in 9M 2026 (-9.0% in Q3 2026) as management intentionally curtailed unprofitable device subsidies."
)
add_para(
    "On a GAAP profitability basis, historical operating income was periodically distorted by non-recurring charges—most notably the **$5,841M Verizon Business Group goodwill impairment in FY2023** (depressing GAAP EBIT to $22,877M / 17.1% margin) and **$3,694M in LTM Q3 2026 special items** ($2,112M severance across Q4 2025 and Q2 2026, $841M asset rationalization, $746M BT international wireline held-for-sale valuation loss, and $492M Frontier integration costs). Stripping out these special items reveals an accelerating core earnings engine: **Consolidated Adjusted EBITDA** rose from $47,800M (FY2023) to $49,997M (FY2025) and **$52,780M in LTM Q3 2026**—culminating in a record **$13,802M (40.2% margin, +240 bps YoY)** in Q3 2026 alone. Simultaneously, CapEx normalized from its $23,087M C-Band peak in FY2022 to $17,011M in FY2025 and $16,674M in LTM Q3 2026, lifting **Management Free Cash Flow (CFO - CapEx)** by +59.2% over four years from $14,054M (FY2022) to **$22,376M (LTM Q3 2026)**."
)

add_chart("chart_02_revenue_and_growth.png", "Consolidated Operating Revenue ($B) & YoY Growth Trajectory (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")
add_chart("chart_05_service_vs_equipment_mix.png", "Structural Mix Shift: High-Margin Service Revenue vs. Wireless Equipment (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")

doc.add_heading("3.2 Revenue Model & Segment Projection Assumptions [ASSUMPTION]", level=2)
add_para(
    "Our 5-year Base Case forecast (**FY2026E–FY2030E**) anchors directly on Q3 2026 actuals, Verizon's raised full-year 2026 guidance, and Frontier Communications' post-closing trajectory across both reportable segments (reconciled $0.00 to consolidated revenue):"
)
add_bullet("**Verizon Consumer Group (VCG — 77.7% of FY26E Revenue):** We project VCG Service & Other revenue to grow **+3.6% in FY2026E** ($88,089M, capturing 11+ months of Frontier residential fiber and +1.15M postpaid phone net additions), **+3.2% in FY2027E** (full-year Frontier + 1-Gig fiber upgrades + FWA expansion), moderating gradually to **+2.1% by FY2030E** ($97,942M). VCG Wireless Equipment revenue declines **-8.5% in FY2026E** and **-2.0% in FY2027E** before stabilizing (+0.0% to +0.5%) as longer 36–40 month handset replacement cycles persist. VCG Segment EBITDA margin expands from 41.0% (FY2025A) to **44.1% (FY2026E)** and **47.3% (FY2030E)** as converged churn drops and device subsidy drag eases.")
add_bullet("**Verizon Business Group (VBG — 20.6% of FY26E Revenue):** Following the Q2 2026 reclassification of Verizon's sub-scale international wireline managed services unit to Corporate & Other (held for sale into the BT JV), we model VBG Service & Other revenue growing **+1.2% in FY2026E** and accelerating modestly to **+1.4%–+1.6% in FY2027E–FY2030E** as SMB wireless, Business FWA, private 5G, and **AI Connect** hyperscaler fiber contracts outweigh residual domestic legacy wireline erosion. VBG Segment EBITDA margin improves sharply from 22.9% (FY2025A) to **27.7% (FY2026E)** and **30.9% (FY2030E)**.")
add_bullet("**Corporate & Other / Eliminations:** Modeled at $2,450M in FY2026E (including transitional held-for-sale international wireline revenue) stepping down to $1,850M by FY2029E–FY2030E following closing of the BT joint venture.")
add_bullet("**Geographic Disclosure Note (No-Fabrication Rule):** Consistent with Verizon's ASC 280 segment footnote, we do not fabricate a domestic vs. international geographic revenue table; >95% of revenue and 89% of employees are U.S.-based, and international exposure declines further upon BT JV close.")

# Segment Revenue Table (Extracted directly from Revenue Model tab!)
seg_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
seg_hdrs = ["Segment Revenue & EBITDA ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
seg_rows = [
    ["VCG Service & Other"] + [fmt_m(ws_rev.cell(6, c).value) for c in seg_cols],
    ["VCG Wireless Equipment"] + [fmt_m(ws_rev.cell(8, c).value) for c in seg_cols],
    ["Total VCG Revenue"] + [fmt_m(ws_rev.cell(10, c).value) for c in seg_cols],
    ["VBG Service & Other"] + [fmt_m(ws_rev.cell(12, c).value) for c in seg_cols],
    ["VBG Wireless Equipment"] + [fmt_m(ws_rev.cell(14, c).value) for c in seg_cols],
    ["Total VBG Revenue"] + [fmt_m(ws_rev.cell(16, c).value) for c in seg_cols],
    ["Corporate & Other / Elims"] + [fmt_m(ws_rev.cell(18, c).value) for c in seg_cols],
    ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(19, c).value) for c in seg_cols],
    ["  Service Revenues & Other"] + [fmt_m(ws_rev.cell(23, c).value) for c in seg_cols],
    ["  Wireless Equipment Revenues"] + [fmt_m(ws_rev.cell(25, c).value) for c in seg_cols],
    ["VCG Segment EBITDA Margin"] + [fmt_p(ws_rev.cell(34, c).value) for c in seg_cols],
    ["VBG Segment EBITDA Margin"] + [fmt_p(ws_rev.cell(38, c).value) for c in seg_cols],
]
add_styled_table(seg_hdrs, seg_rows, col_widths=[1.8] + [0.52]*10, bold_rows=[2, 5], total_rows=[7], font_sz=6.9,
                 caption="Table 2: Segment Revenue Disaggregation & Profitability Model (FY2022A–FY2030E)",
                 source="Verizon Financial Model (Revenue Model Tab); Historicals per Form 10-K/10-Q; Projections [ASSUMPTION].")

add_chart("chart_06_segment_ebitda_margins.png", "Segment Profitability: VCG (45%+ Margin) & VBG Turnaround (FY22A–FY30E)", "Verizon Segment Disclosures & Equity Research Model [ASSUMPTION].")

doc.add_heading("3.3 Margin, OpEx, CapEx, Spectrum & Cash Flow Assumptions [ASSUMPTION]", level=2)
add_para(
    "**Operating Expense & Margin Discipline:** We model **Cost of Services** improving modestly from 24.65% of Service Revenue (FY2025A) to **24.6% (FY2026E)** and **24.2% (FY2030E)** as copper network decommissioning and Frontier backbone integration offset fiber maintenance growth. **Cost of Wireless Equipment** steps down from 115.0% of Equipment Revenue (9M 2026) to **114.5% (FY2026E)** and **113.0% (FY2028E–FY2030E)** on reduced promotional handset subsidies. **SG&A (inclusive of ~$1.05B/yr pre-tax SBC strictly expensed)** declines from 24.5% of revenue in FY2025A to **23.4% in FY2026E** (still burdened by ~$2.05B of restructuring/BT disposition/integration charges) and **22.6% in FY2027E**, reaching **21.9% by FY2030E**—capturing realistic net operating leverage from the >13,000 workforce reduction, 274 store divestitures, and >$1.0B Frontier cost synergies without over-extrapolating margins. As a result, **GAAP Operating EBITDA margin** expands realistically from 34.5% (FY2025A) / 34.9% (LTM) to **36.9% (FY2026E)**, **38.5% (FY2027E)**, and **40.1% (FY2030E)**, while **Consolidated Adjusted EBITDA** reaches **$53,576M (FY2026E)** and **$60,186M (FY2030E)**."
)
add_para(
    "**Cash Flow, Capital Intensity & Balance Sheet Integrity:** Network & Fiber CapEx is modeled at **$16,209M in FY2026E** (11.6% of revenue, right inside management's $16.0B–$16.5B guidance) before stepping up slightly to **$17,343M–$17,570M (11.7%–12.2% of revenue)** during FY2027E–FY2030E to fund the 40M–50M fiber passings buildout and AI Connect edge projects. Crucially, unlike simplified telecom models that ignore spectrum auctions, we explicitly model **$4,500M of wireless spectrum license outlays in FY2026E** (reflecting $4,384M actual spent in 9M 2026) and **$2,000M/year in FY2027E–FY2030E** for ongoing spectrum replenishment, alongside **$2.8B–$3.5B/year of working capital / device payment plan receivable absorption**. Even after these conservative cash outflows, **Management FCF (CFO - CapEx)** expands from **$22,623M in FY2026E** to **$26,589M in FY2030E** (**$122.0B cumulative 5-year FCF**), funding **$59.7B in cumulative cash dividends**, **$26.0B in cumulative share repurchases**, and **$20.7B in cumulative net debt paydown** while reducing **Net Unsecured Leverage from 2.34x (Q3 2026) to 1.70x (FY2030E)**."
)

add_chart("chart_10_ebit_and_ebitda_margins.png", "Profitability Trajectory: GAAP EBIT vs. GAAP & Adjusted EBITDA Margins (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")
add_chart("chart_11_opex_structure_bridge.png", "Operating Expense Structure Evolution (% of Revenue, FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")
add_chart("chart_12_eps_trajectory_gaap_vs_adj.png", "GAAP Diluted EPS, Non-GAAP Adjusted EPS & Dividends Per Share (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")
add_chart("chart_13_cfo_capex_fcf_bridge.png", "Cash Flow Harvest: CFO, CapEx, Spectrum Outlays & Management FCF (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")
add_chart("chart_14_capital_allocation_returns.png", "Shareholder Capital Returns (Dividends + $25B Buyback Auth) & FCF Coverage (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")

doc.add_heading("3.4 Balance Sheet, Debt Stack & Deleveraging Trajectory", level=2)
add_para(
    "As of September 30, 2026 (Q3 2026 Form 10-Q), Verizon's balance sheet reflects the full consolidation of Frontier Communications ($16,483M acquired net PP&E, $7,860M goodwill, $3,113M customer/other intangibles, and $12,883M fair value assumed debt—of which $12.4B principal was promptly retired/refinanced via $12.1B of 30-year junior subordinated hybrid notes and prefunded cash). Total Carrying Gross Debt stood at **$166,233M** ($23,889M current + $142,344M long-term), comprising **$136,095M of Unsecured Debt** (including $15,758M of junior subordinated notes receiving $7,879M / 50% rating-agency equity credit) and **$30,138M of non-recourse Asset-Backed Securitized (ABS) device-receivable debt** (with ~$2.5B of finance lease obligations embedded inside debt). Separately, Verizon carried **$22,735M of ASC 842 operating lease liabilities** ($4,772M current + $17,963M non-current), primarily for macro wireless tower leases with American Tower (~11,300 towers renewed March 2025) and Vertical Bridge (>6,000 towers monetized Dec 2024 for $2.8B upfront)."
)
add_chart("chart_15_debt_stack_composition.png", "Q3 2026 Debt & ASC 842 Lease Bridge: Gross Debt ($166.2B) vs. Net Unsecured ($123.7B)", "Verizon Q3 2026 Form 10-Q & Form 8-K (2026-10-26).")
add_chart("chart_16_deleveraging_trajectory.png", "Post-Frontier Deleveraging Trajectory: Gross Debt, Net Unsecured Debt & Leverage (FY22A–FY30E)", "Verizon Form 10-K/10-Q Filings & Equity Research Model [ASSUMPTION].")

doc.add_heading("3.5 Bear / Base / Bull Scenario Analysis [ASSUMPTION]", level=2)
add_para(
    "Our integrated Excel workbook incorporates a single live `Case` selector (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`) that dynamically re-solves the entire 3-statement model (maintaining `0.00` Balance Sheet integrity across every period in all three cases) and flows directly into DCF and Valuation Summary:"
)

sc_rows = [
    ["FY2025A–FY2030E Revenue CAGR", "+0.5%", "+1.7%", "+2.4%"],
    ["FY2030E Consolidated Revenue ($M)", f"${SNAP['bear']['rev'][9]:,.0f}", f"${SNAP['base']['rev'][9]:,.0f}", f"${SNAP['bull']['rev'][9]:,.0f}"],
    ["FY2030E GAAP Operating EBITDA ($M)", f"${SNAP['bear']['gaap_ebitda'][9]:,.0f}", f"${SNAP['base']['gaap_ebitda'][9]:,.0f}", f"${SNAP['bull']['gaap_ebitda'][9]:,.0f}"],
    ["FY2030E GAAP EBITDA Margin (%)", f"{SNAP['bear']['gaap_ebitda'][9]/SNAP['bear']['rev'][9]*100:.1f}%", f"{SNAP['base']['gaap_ebitda'][9]/SNAP['base']['rev'][9]*100:.1f}%", f"{SNAP['bull']['gaap_ebitda'][9]/SNAP['bull']['rev'][9]*100:.1f}%"],
    ["FY2030E Non-GAAP Adjusted EPS ($)", f"${SNAP['bear']['adj_eps'][9]:.2f}", f"${SNAP['base']['adj_eps'][9]:.2f}", f"${SNAP['bull']['adj_eps'][9]:.2f}"],
    ["FY2030E Management FCF ($M)", f"${SNAP['bear']['mgmt_fcf'][9]:,.0f}", f"${SNAP['base']['mgmt_fcf'][9]:,.0f}", f"${SNAP['bull']['mgmt_fcf'][9]:,.0f}"],
    ["FY2030E Net Unsecured Leverage (x)", f"{SNAP['bear']['net_unsec_lev'][9]:.2f}x", f"{SNAP['base']['net_unsec_lev'][9]:.2f}x", f"{SNAP['bull']['net_unsec_lev'][9]:.2f}x"],
    ["Terminal Growth (g) / Exit Multiple", "1.00% / 6.5x", "1.50% / 7.5x", "2.00% / 8.5x"],
    ["Implied DCF Perpetuity Share Price ($)", f"${SNAP['bear']['dcf_perp_px']:.2f}", f"${SNAP['base']['dcf_perp_px']:.2f}", f"${SNAP['bull']['dcf_perp_px']:.2f}"],
    ["Blended 12M Target Price (Unrounded)", f"${SNAP['bear']['target_raw']:.2f}", f"${SNAP['base']['target_raw']:.2f}", f"${SNAP['bull']['target_raw']:.2f}"],
    ["Implied Price Return vs. $47.25 Spot", f"{(SNAP['bear']['target_raw']/47.25-1)*100:+.1f}%", f"{(SNAP['base']['target_raw']/47.25-1)*100:+.1f}%", f"{(SNAP['bull']['target_raw']/47.25-1)*100:+.1f}%"],
    ["Scenario Probability Weight", "20%", "60%", "20%"],
]
add_styled_table(
    ["Scenario Metric (FY2026E–FY2030E)", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"],
    sc_rows, col_widths=[2.8, 1.4, 1.4, 1.4], bold_rows=[2, 5, 8], total_rows=[9], font_sz=8.2,
    caption="Table 3: Bear / Base / Bull Financial & Valuation Scenario Matrix (Prob-Weighted Expected Value: $64.65)",
    source="Verizon Financial Model (Scenarios, DCF & Valuation Summary Tabs) [ASSUMPTION]."
)

add_chart("chart_17_scenario_revenue_ebitda.png", "Scenario Comparison: Consolidated Adjusted EBITDA Trajectory (FY26E–FY30E)", "Verizon Financial Model Scenarios Tab [ASSUMPTION].")
add_chart("chart_18_scenario_fcf_comparison.png", "Scenario Comparison: Management FCF vs. Annual Dividend Requirement (FY26E–FY30E)", "Verizon Financial Model Scenarios Tab [ASSUMPTION].")

# ═════════════════════════════════════════════════════════════════════════════
# SECTION 4: VALUATION ANALYSIS
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("4. VALUATION ANALYSIS & PRICE TARGET RECONCILIATION", level=1)

val_secs = parse_md_sections(VAL_MD)
for key, heading, charts_v in [
    ("1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION", "4.1 Executive Valuation Summary", []),
    ("2. DEBT, LEASE & CAPITAL STRUCTURE BRIDGE (APPLES-TO-APPLES DISCIPLINE)", "4.2 Capital Structure, Debt Stack & ASC 842 / SBC Discipline", []),
    ("3. WACC BUILD (GROSS-CAPITALIZATION WEIGHTS)", "4.3 Gross-Capitalization WACC Build (7.41%)", [
        ("chart_19_wacc_composition.png", "Gross-Capitalization WACC Build (E + D + P; Hamada Re-Levered βL = 0.880)", "Yahoo Finance (^TNX 4.92%, 2026-11-30), Q3 2026 10-Q & Model WACC Tab."),
    ]),
    ("4. DISCOUNTED CASH FLOW (DCF) VALUATION", "4.4 Discounted Cash Flow (DCF) Valuation & 5x5 Sensitivity", [
        ("chart_20_dcf_ev_to_equity_bridge.png", "Base Case DCF Waterfall: Enterprise Value ($457.4B) to Implied Equity Value ($71.15/sh)", "Verizon Financial Model DCF Tab (Base Case) [ASSUMPTION]."),
        ("chart_28_dcf_sensitivity_heatmap.png", "DCF 5x5 Live-Formula Sensitivity Heatmap (WACC vs. Terminal Growth Rate g)", "Verizon Financial Model DCF Tab Live SUMPRODUCT Grid [ASSUMPTION]."),
    ]),
    ("5. COMPARABLE COMPANY ANALYSIS (10 U.S. & GLOBAL PEERS)", "4.5 Comparable Company Analysis (10 U.S. & Global Peers)", [
        ("chart_29_comps_ev_ebitda_vs_margin.png", "Peer Valuation Benchmarking: EV/LTM EBITDA & Forward P/E vs. Cash Dividend Yield", "Yahoo Finance (2026-11-30) & Verizon Model Comps Tab."),
    ]),
    ("6. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS", "4.6 Valuation Reconciliation, Football Field & Catalysts", [
        ("chart_32_valuation_football_field.png", "Verizon (NYSE: VZ) Valuation Football Field — Converging on $65.00 Target (+37.6%)", "Verizon Financial Model Valuation Summary Tab [ASSUMPTION]."),
    ]),
]:
    doc.add_heading(heading, level=2)
    render_md_block(val_secs[key])
    for fn, ttl, src in charts_v:
        add_chart(fn, ttl, src)

# ═════════════════════════════════════════════════════════════════════════════
# APPENDICES A, B, C (EXTENDED TABLES, HYPERLINKED SOURCES, DISCLOSURES)
# ═════════════════════════════════════════════════════════════════════════════
doc.add_page_break()
doc.add_heading("APPENDIX A: EXTENDED INTEGRATED FINANCIAL MODEL TABLES", level=1)

# Appendix A.1: Full 10-Period Income Statement
is_rows = [
    ["Service Revenues & Other"] + [fmt_m(ws_is.cell(5, c).value) for c in seg_cols],
    ["Wireless Equipment Revenues"] + [fmt_m(ws_is.cell(6, c).value) for c in seg_cols],
    ["Total Operating Revenues"] + [fmt_m(ws_is.cell(7, c).value) for c in seg_cols],
    ["Cost of Services (excl. D&A)"] + [fmt_m(ws_is.cell(9, c).value) for c in seg_cols],
    ["Cost of Wireless Equipment"] + [fmt_m(ws_is.cell(10, c).value) for c in seg_cols],
    ["SG&A Expense (incl. SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in seg_cols],
    ["Depreciation & Amortization"] + [fmt_m(ws_is.cell(12, c).value) for c in seg_cols],
    ["VBG Goodwill Impairment"] + [fmt_m(ws_is.cell(13, c).value) for c in seg_cols],
    ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in seg_cols],
    ["  GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(16, c).value) for c in seg_cols],
    ["GAAP Operating EBITDA"] + [fmt_m(ws_is.cell(17, c).value) for c in seg_cols],
    ["Consolidated Adjusted EBITDA"] + [fmt_m(ws_is.cell(20, c).value) for c in seg_cols],
    ["Interest Expense"] + [fmt_m(ws_is.cell(25, c).value) for c in seg_cols],
    ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(26, c).value) for c in seg_cols],
    ["Income Tax Provision"] + [fmt_m(ws_is.cell(27, c).value) for c in seg_cols],
    ["Net Income Attributable to VZ"] + [fmt_m(ws_is.cell(31, c).value) for c in seg_cols],
    ["Diluted Shares (M)"] + [f"{ws_is.cell(34, c).value:,.0f}" for c in seg_cols],
    ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is.cell(36, c).value) for c in seg_cols],
    ["Non-GAAP Adjusted EPS ($)"] + [fmt_d(ws_is.cell(37, c).value) for c in seg_cols],
]
add_styled_table(
    ["Consolidated Income Statement ($M)"] + seg_hdrs[1:], is_rows,
    col_widths=[1.8] + [0.52]*10, bold_rows=[2, 10, 11, 18], total_rows=[8, 15, 17], font_sz=6.8,
    caption="Table A1: Consolidated Income Statement — Historical & Base Case Forecast (FY2022A–FY2030E)",
    source="Verizon Financial Model (Income Statement Tab); FY22A-Q3 26 per SEC Filings; FY26E-FY30E [ASSUMPTION]."
)

# Appendix A.2: Full 10-Period Cash Flow Statement
cf_rows = [
    ["Consolidated Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in seg_cols],
    ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in seg_cols],
    ["Deferred Income Taxes"] + [fmt_m(ws_cf.cell(8, c).value) for c in seg_cols],
    ["Other Non-Cash Adjustments"] + [fmt_m(ws_cf.cell(9, c).value) for c in seg_cols],
    ["Working Capital & DPP Changes"] + [fmt_m(ws_cf.cell(10, c).value) for c in seg_cols],
    ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in seg_cols],
    ["Capital Expenditures (incl. SW)"] + [fmt_m(ws_cf.cell(13, c).value) for c in seg_cols],
    ["Business Acq. (Frontier/Starry)"] + [fmt_m(ws_cf.cell(14, c).value) for c in seg_cols],
    ["Wireless Spectrum Licenses"] + [fmt_m(ws_cf.cell(15, c).value) for c in seg_cols],
    ["Net Cash Used in Investing (CFI)"] + [fmt_m(ws_cf.cell(17, c).value) for c in seg_cols],
    ["Net Debt Issuances / (Repay)"] + [fmt_m(ws_cf.cell(19, c).value) for c in seg_cols],
    ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(20, c).value) for c in seg_cols],
    ["Share Repurchases (Treasury)"] + [fmt_m(ws_cf.cell(21, c).value) for c in seg_cols],
    ["Net Cash from Financing (CFF)"] + [fmt_m(ws_cf.cell(23, c).value) for c in seg_cols],
    ["Ending Unrestricted Cash"] + [fmt_m(ws_cf.cell(27, c).value) for c in seg_cols],
    ["Management FCF (CFO - CapEx)"] + [fmt_m(ws_cf.cell(30, c).value) for c in seg_cols],
    ["Post-Spectrum Economic FCF"] + [fmt_m(ws_cf.cell(32, c).value) for c in seg_cols],
]
add_styled_table(
    ["Consolidated Cash Flow ($M)"] + seg_hdrs[1:], cf_rows,
    col_widths=[1.8] + [0.52]*10, bold_rows=[9, 13, 14, 16], total_rows=[5, 15], font_sz=6.8,
    caption="Table A2: Consolidated Statement of Cash Flows & Free Cash Flow Metrics (FY2022A–FY2030E)",
    source="Verizon Financial Model (Cash Flow Statement Tab); Historicals per SEC Filings; Projections [ASSUMPTION]."
)

# Appendix A.3: Balance Sheet & Debt Bridge
bs_hdrs = ["Balance Sheet & Credit ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
bs_rows = [
    ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in seg_cols],
    ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(7, c).value) for c in seg_cols],
    ["Total Current Assets"] + [fmt_m(ws_bs.cell(10, c).value) for c in seg_cols],
    ["Property, Plant & Equip., Net"] + [fmt_m(ws_bs.cell(11, c).value) for c in seg_cols],
    ["Wireless Licenses"] + [fmt_m(ws_bs.cell(13, c).value) for c in seg_cols],
    ["Goodwill & Other Intangibles"] + [fmt_m(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value) for c in seg_cols],
    ["Operating Lease ROU Assets"] + [fmt_m(ws_bs.cell(16, c).value) for c in seg_cols],
    ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in seg_cols],
    ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(25, c).value) for c in seg_cols],
    ["Total Long-Term Liabilities"] + [fmt_m(ws_bs.cell(31, c).value) for c in seg_cols],
    ["Total Equity (incl. NCI)"] + [fmt_m(ws_bs.cell(40, c).value) for c in seg_cols],
    ["Balance Sheet Check (Must=0)"] + [f"{ws_bs.cell(42, c).value:.2f}" for c in seg_cols],
    ["Total Carrying Gross Debt"] + [fmt_m(ws_bs.cell(45, c).value) for c in seg_cols],
    ["Management Net Unsecured Debt"] + [fmt_m(ws_bs.cell(50, c).value) for c in seg_cols],
    ["Net Unsecured Debt / Adj EBITDA"] + [f"{ws_bs.cell(51, c).value:.2f}x" for c in seg_cols],
    ["ASC 842 Op. Lease Liabs (Memo)"] + [fmt_m(ws_bs.cell(53, c).value) for c in seg_cols],
]
add_styled_table(
    bs_hdrs, bs_rows, col_widths=[1.8] + [0.52]*10, bold_rows=[2, 8, 9, 10, 12, 13], total_rows=[7, 11, 14], font_sz=6.8,
    caption="Table A3: Consolidated Balance Sheet & Debt/Leverage Bridge (FY2022A–FY2030E; Balance Check = 0.00)",
    source="Verizon Financial Model (Balance Sheet Tab); Historicals per SEC Filings; Projections [ASSUMPTION]."
)

# Appendix B: Data Sources & References (Clickable External Hyperlinks — Zero Bare URLs!)
doc.add_page_break()
doc.add_heading("APPENDIX B: DATA SOURCES & REFERENCES", level=1)
add_para("All primary quantitative data in this report and its linked Excel financial model were extracted directly from Verizon Communications Inc.'s SEC EDGAR filings (CIK 0000732712) and live Yahoo Finance market feeds as of November 30, 2026.", space_after=6)

doc.add_heading("B.1 Primary SEC EDGAR Filings", level=2)
sec_links = [
    ("Verizon Form 10-Q (Q3 FY2026, ended Sept 30, 2026) — Filed October 29, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000073271226000052/vz-20260930.htm"),
    ("Verizon Form 8-K (Q3 FY2026 Earnings Release & Non-GAAP Schedules) — Filed October 26, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000073271226000049/vz-20261026.htm"),
    ("Verizon Form 8-K (Election of Charles Phillips to Board of Directors) — Filed September 29, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000119312526407520/d130372d8k.htm"),
    ("Verizon Form 8-K (CEO Dan Schulman Employment Extension through Dec 2028) — Filed July 24, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000119312526315236/d174102d8k.htm"),
    ("Verizon DEF 14A (2026 Definitive Proxy Statement) — Filed April 6, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000130817926000210/vz014688_def14a.htm"),
    ("Verizon Form 10-K (FY2025 Annual Report) — Filed February 17, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000073271226000007/vz-20251231.htm"),
    ("Verizon Form 8-K (Departure of Sowmyanarayan Sampath) — Filed February 5, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000119312526039415/d724844d8k.htm"),
    ("Verizon Form 8-K (FY2025 Q4 Earnings Release) — Filed January 30, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000073271226000003/vz-20260130.htm"),
    ("Verizon Form 8-K (Completion of Frontier Communications Acquisition) — Filed January 20, 2026", "https://www.sec.gov/Archives/edgar/data/732712/000119312526016059/d198618d8k.htm"),
    ("Verizon Form 8-K (Workforce Reduction & Q4 2025 Severance Charge) — Filed November 20, 2025", "https://www.sec.gov/Archives/edgar/data/732712/000073271225000119/vz-20251120.htm"),
    ("Verizon Form 8-K (Appointment of Dan Schulman as Chief Executive Officer) — Filed October 6, 2025", "https://www.sec.gov/Archives/edgar/data/732712/000119312525231018/d78591d8k.htm"),
    ("Verizon Form 10-K (FY2024 Annual Report) — Filed February 12, 2025", "https://www.sec.gov/Archives/edgar/data/732712/000073271225000006/vz-20241231.htm"),
    ("Verizon Form 10-K (FY2023 Annual Report) — Filed February 9, 2024", "https://www.sec.gov/Archives/edgar/data/732712/000073271224000010/vz-20231231.htm"),
]
for lbl, url in sec_links:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.space_after = Pt(2.5)
    r0 = p.add_run("• ")
    r0.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_hyperlink(p, lbl, url)

doc.add_heading("B.2 Market Feeds, Investor Relations & Industry Sources", level=2)
ext_links = [
    ("Verizon Investor Relations — Executive Leadership Biographies (Accessed 2026-11-30)", "https://www.verizon.com/about/our-company/executive-bios"),
    ("Verizon Newsroom — Acquisition of Frontier Communications Announcement (September 5, 2024)", "https://www.verizon.com/about/news/verizon-to-acquire-frontier"),
    ("Fierce Network — Verizon Names Alfonso Villanueva Head of Consumer Division (July 30, 2026)", "https://www.fierce-network.com/wireless/verizon-names-alfonso-villanueva-head-consumer-division"),
    ("NextGComm — Verizon Q3 2026 Earnings Brief: Frontier Synergies & FWA Targets (October 30, 2026)", "https://www.nextgcomm.com/verizon-q3-2026-earnings-brief/"),
    ("Yahoo Finance Live Market Feed (yfinance, 2026-11-30): VZ, ^GSPC, ^TNX, FX & 10 Telecom/Cable Peers", "https://finance.yahoo.com/quote/VZ"),
]
for lbl, url in ext_links:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.space_after = Pt(2.5)
    r0 = p.add_run("• ")
    r0.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_hyperlink(p, lbl, url)

# Appendix C: Mandatory Disclosures & Important Disclaimers
doc.add_heading("APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
disclosures = [
    ("Draft Status & Internal Review Only:", "This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared for internal institutional equity research review and workflow staging and must not be published externally, distributed to clients, or relied upon for trading decisions without independent human analyst verification and supervisory sign-off."),
    ("No Investment Advice or Solicitation:", "Nothing in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell any security, debt instrument, or derivative of Verizon Communications Inc. (NYSE: VZ) or any comparable company referenced herein. Investors should conduct their own independent due diligence and consult licensed financial advisors."),
    ("Forward-Looking Estimates & Methodology Disclosure:", "All historical financial figures are sourced directly from audited SEC EDGAR Form 10-K/10-Q/8-K filings and verified live market feeds as of November 30, 2026. All forward projections (FY2026E–FY2030E), cost of capital inputs, synergy expectations, and valuation multiples represent explicit analyst estimates tagged [ASSUMPTION] and are subject to substantial operational, competitive, credit, and macroeconomic uncertainty. Any unavailable primary disclosures (such as domestic vs. international geographic revenue disaggregation) are omitted rather than fabricated."),
    ("GAAP vs. Non-GAAP Accounting Discipline:", "GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout this report and its linked Excel workbook. Stock-Based Compensation (~$1.05B/year pre-tax) and ASC 842 operating lease costs ($5.73B in FY2025) are retained strictly as real operating expenses in GAAP EBIT and DCF Unlevered Free Cash Flow; ASC 842 operating lease liabilities ($22,735M at Q3 2026) are excluded from the Enterprise Value bridge to prevent double-counting lease obligations."),
    ("Standardized Rating Definitions:", "BUY implies >= +15.0% expected 12-month price appreciation; HOLD implies -10.0% to +15.0%; SELL implies <= -10.0%. Ratings reflect fundamental valuation relative to spot closing price ($47.25 on 2026-11-30) and are subject to change without notice."),
]
for title, body in disclosures:
    add_para(f"**{title}** {body}", space_after=4, size=8.8)

# Review Sign-Off Box
add_styled_table(
    ["Review Role", "Assigned Reviewer / Status", "Date"],
    [
        ["Lead Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
        ["Supervisory Analyst / Research Committee", "[SUPERVISORY REVIEW — PENDING]", "[PENDING]"],
        ["Linked Model & QA Verification", "VZ_Financial_Model_2026-11-30.xlsx (recalc_xlsx & validate_dcf PASS)", "2026-11-30"],
    ],
    col_widths=[2.4, 3.4, 1.2], font_sz=8.5,
    caption="Internal Analyst Review & Compliance Sign-Off Block"
)

doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({fig_counter} embedded charts)")
