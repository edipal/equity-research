#!/usr/bin/env python3
"""
AstraZeneca PLC (AZN) — Task 5 Programmatic DOCX Initiation Report Assembler
Generates research/companies/AZN/reports/AZN_Initiation_Report_2026-11-28.docx
Reads cached values directly from audited AZN_Financial_Model_2026-11-28.xlsx (data_only=True),
integrates Task 1 prose verbatim (clean Word styles, zero raw markdown), embeds all 18 300-DPI
charts (width <= 6.0"), clickable hyperlinks, native Word TOC & PAGE/NUMPAGES fields, and
mandatory Disclosures & Important Disclaimers appendix.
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/AZN")
MODEL_PATH = BASE_DIR / "models/AZN_Financial_Model_2026-11-28.xlsx"
TASK1_MD = BASE_DIR / "reports/AZN_Research_Document_2026-11-28.md"
TASK3_MD = BASE_DIR / "reports/AZN_Valuation_Analysis_2026-11-28.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/AZN_Initiation_Report_2026-11-28.docx"

# Institutional Palette
NAVY_HEX   = "1F4E79"
SUB_HEX    = "D9E1F2"
ZEBRA_HEX  = "F2F5F9"
HIGH_HEX   = "BDD7EE"
RED_HEX    = "C00000"
NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB  = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)

# Load Audited Excel Workbook Cached Values
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev = wb["Revenue Model"]
ws_is  = wb["Income Statement"]
ws_cf  = wb["Cash Flow Statement"]
ws_bs  = wb["Balance Sheet"]
ws_sc  = wb["Scenarios"]
ws_w   = wb["WACC"]
ws_dcf = wb["DCF"]
ws_c   = wb["Comparable Companies"]
ws_v   = wb["Valuation Summary"]

def num(ws, cell_ref):
    v = ws[cell_ref].value
    return float(v) if v is not None else 0.0

def fmt_m(v):
    if v is None or isinstance(v, str): return str(v) if v else "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < -0.5 else f"{v:,.0f}"

def fmt_p(v):
    if v is None or isinstance(v, str): return str(v) if v else "—"
    return f"${float(v):,.2f}"

def fmt_pct(v, dec=1):
    if v is None or isinstance(v, str): return str(v) if v else "—"
    return f"{float(v)*100:.{dec}f}%"

def fmt_x(v):
    if v is None or isinstance(v, str): return str(v) if v else "—"
    return f"{float(v):.1f}x"


# ---------------------------------------------------------------------------
# XML Helpers (Shading, Borders, Hyperlinks, Fields, Margins)
# ---------------------------------------------------------------------------
def set_cell_bg(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)

def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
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
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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

def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, font_size=8.2):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = HIGH_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_b
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    return tbl

fig_counter = 0

def add_chart(doc, fname, title, source, width_in=5.9):
    global fig_counter
    fig_counter += 1
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r_cap = p_cap.add_run(f"Figure {fig_counter} — {title}")
    r_cap.font.name = "Calibri"
    r_cap.font.size = Pt(9.5)
    r_cap.font.bold = True
    r_cap.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHARTS_DIR / fname), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(8)
    r_src = p_src.add_run(f"Source: {source}")
    r_src.font.name = "Calibri"
    r_src.font.size = Pt(8)
    r_src.font.italic = True
    r_src.font.color.rgb = MUTED_RGB

def add_rich_runs(p, text, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and `code` cleanly into Word runs — zero raw markdown syntax left!"""
    # Clean markdown links [label](url) -> label (urls handled in Appendix B)
    text = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', text)
    text = re.sub(r'`([^`]+)`', r'\1', text)
    tokens = re.split(r'(\*\*[^*]+\*\*|\*[^*]+\*)', text)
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
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color

def add_body_para(doc, text, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p

def add_bullet_para(doc, text, bullet="• ", space_after=3.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)
    return p

def add_sec_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB if level <= 2 else DARK_RGB
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.2))
        r.font.bold = True
    if level == 1:
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    return p

def render_md_section(doc, md_text):
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    lines = md_text.strip().splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip().replace("`", ""), level=3)
            i += 1
        elif ln.startswith("## "):
            add_sec_heading(doc, ln[3:].strip().replace("`", ""), level=2)
            i += 1
        elif ln.startswith("|") and i + 1 < len(lines) and lines[i+1].strip().startswith("|---"):
            # Markdown table -> styled Word table
            hdrs = [c.strip().replace("**", "").replace("*", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            b_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells):
                    b_rows.append(len(trows))
                clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                trows.append(clean_cells)
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=b_rows, font_size=7.8)
        elif re.match(r'^[-*]\s+', ln):
            add_bullet_para(doc, re.sub(r'^[-*]\s+', '', ln))
            i += 1
        elif re.match(r'^\d+\.\s+', ln):
            m = re.match(r'^(\d+\.\s+)(.*)', ln)
            add_bullet_para(doc, m.group(2), bullet=m.group(1))
            i += 1
        elif ln.startswith("*") and ln.endswith("*") and ln.lower().startswith("*source:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(8)
            r.font.italic = True
            r.font.color.rgb = MUTED_RGB
            i += 1
        else:
            add_body_para(doc, ln)
            i += 1


# ---------------------------------------------------------------------------
# Initialize Document & Page Setup (Letter, 0.75" Margins -> 7.0" Text Width)
# ---------------------------------------------------------------------------
doc = Document()
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True

    # Running Header (pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("AstraZeneca PLC (NYSE / LSE / STO: AZN)  |  INITIATING COVERAGE (DRAFT)  |  November 28, 2026")
    rh.font.name = "Calibri"
    rh.font.size = Pt(8)
    rh.font.color.rgb = MUTED_RGB

    # Running Footer (pages 2+) with Draft Banner + PAGE of NUMPAGES
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    rf1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
    rf1.font.name = "Calibri"
    rf1.font.size = Pt(8)
    rf1.font.color.rgb = MUTED_RGB
    r_pg = ftr.add_run()
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(8)
    add_field(r_pg, "PAGE")
    rf2 = ftr.add_run(" of ")
    rf2.font.name = "Calibri"
    rf2.font.size = Pt(8)
    rf2.font.color.rgb = MUTED_RGB
    r_np = ftr.add_run()
    r_np.font.name = "Calibri"
    r_np.font.size = Pt(8)
    add_field(r_np, "NUMPAGES")

    # First-page footer
    f1 = sec.first_page_footer.paragraphs[0]
    f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf_first = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
    rf_first.font.name = "Calibri"
    rf_first.font.size = Pt(8)
    rf_first.font.bold = True
    rf_first.font.color.rgb = RED_RGB

doc.styles["Normal"].font.name = "Calibri"
doc.styles["Normal"].font.size = Pt(9.5)

# Key Cached Headlines from Audited Excel Model
CURR_PX   = num(ws_dcf, "C8")
TGT_PX    = num(ws_v, "D13")
TGT_UNR   = num(ws_v, "D12")
IMP_RET   = num(ws_v, "D15")
DIV_YLD   = num(ws_v, "D16")
TOT_RET   = num(ws_v, "D17")
RATING    = str(ws_v["D18"].value).upper()
MCAP_DIL  = num(ws_dcf, "C14") / 1000.0
EV_CURR   = num(ws_dcf, "C20") / 1000.0
WACC_VAL  = num(ws_w, "C30")
G_BASE    = num(ws_dcf, "C22")
PERP_PX   = num(ws_dcf, "C59")
EXIT_PX   = num(ws_dcf, "D59")
REV_30E   = num(ws_is, "K7") / 1000.0

# ===========================================================================
# PAGE 1: INITIATING COVERAGE TEARSHEET
# ===========================================================================
# Draft Banner Bar
t_draft = doc.add_table(rows=1, cols=1)
t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
c_d = t_draft.cell(0, 0)
c_d.width = Inches(7.0)
set_cell_bg(c_d, "FCE4D6")
set_cell_margins(c_d, top=35, bottom=35, left=80, right=80)
pd1 = c_d.paragraphs[0]
pd1.alignment = WD_ALIGN_PARAGRAPH.CENTER
pd1.paragraph_format.space_before = Pt(0)
pd1.paragraph_format.space_after = Pt(0)
rd1 = pd1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rd1.font.name = "Calibri"
rd1.font.size = Pt(8.5)
rd1.font.bold = True
rd1.font.color.rgb = RED_RGB

# Main Navy Header Banner
t_hdr = doc.add_table(rows=1, cols=2)
t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
for j, (txt, align, w) in enumerate([
    ("INITIATING COVERAGE  |  AstraZeneca PLC (NYSE / LSE / STO: AZN)", WD_ALIGN_PARAGRAPH.LEFT, 5.2),
    ("November 28, 2026\nIFRS | USD", WD_ALIGN_PARAGRAPH.RIGHT, 1.8),
]):
    cell = t_hdr.cell(0, j)
    cell.width = Inches(w)
    set_cell_bg(cell, NAVY_HEX)
    set_cell_margins(cell, top=60, bottom=60, left=80, right=80)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(txt)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5 if j == 0 else 8.5)
    r.font.bold = True
    r.font.color.rgb = WHITE_RGB

sp0 = doc.add_paragraph()
sp0.paragraph_format.space_before = Pt(2)
sp0.paragraph_format.space_after = Pt(2)

# Top Two-Column Grid: Left = Rating Box + Analyst Block | Right = Figure 1 Stock Chart
t_top = doc.add_table(rows=1, cols=2)
t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
left_c = t_top.cell(0, 0)
right_c = t_top.cell(0, 1)
left_c.width = Inches(2.55)
right_c.width = Inches(4.45)
set_cell_bg(left_c, ZEBRA_HEX)
set_cell_margins(left_c, top=60, bottom=60, left=75, right=75)
set_cell_margins(right_c, top=20, bottom=20, left=60, right=20)

rating_lines = [
    ("Rating:", f"{RATING} (Hold: -10% to +15%)", True),
    ("Price (2026-11-27):", f"${CURR_PX:,.2f} (1:1 Ord. Sh.)", False),
    ("12M Price Target:", f"${TGT_PX:,.2f} ({IMP_RET*100:+.1f}%)", True),
    ("Total Return (incl. Div):", f"{TOT_RET*100:+.1f}% (Div Yield {DIV_YLD*100:.1f}%)", False),
    ("52-Week Range:", "$155.62 – $208.62", False),
    ("Diluted Market Cap:", f"${MCAP_DIL:,.1f}B (1,561.1M sh)", False),
    ("Enterprise Value:", f"${EV_CURR:,.1f}B (A1 / A+ Rated)", False),
    ("Bear / Base / Bull:", "$151 / $201 / $251", False),
]
p_rb = left_c.paragraphs[0]
p_rb.paragraph_format.space_before = Pt(0)
p_rb.paragraph_format.space_after = Pt(2)
r_rbt = p_rb.add_run("INVESTMENT SUMMARY")
r_rbt.font.name = "Calibri"; r_rbt.font.size = Pt(9); r_rbt.font.bold = True; r_rbt.font.color.rgb = NAVY_RGB

for k, v, bflag in rating_lines:
    p = left_c.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1.5)
    rk = p.add_run(f"{k} ")
    rk.font.name = "Calibri"; rk.font.size = Pt(8); rk.font.bold = True; rk.font.color.rgb = DARK_RGB
    rv = p.add_run(v)
    rv.font.name = "Calibri"; rv.font.size = Pt(8); rv.font.bold = bflag
    rv.font.color.rgb = NAVY_RGB if bflag else DARK_RGB

p_ab = left_c.add_paragraph()
p_ab.paragraph_format.space_before = Pt(4)
p_ab.paragraph_format.space_after = Pt(0)
r_ab = p_ab.add_run(
    "Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\n"
    "Review Date: 2026-11-28\nStatus: DRAFT — INTERNAL REVIEW ONLY"
)
r_ab.font.name = "Calibri"; r_ab.font.size = Pt(7.5); r_ab.font.italic = True; r_ab.font.color.rgb = MUTED_RGB

# Right Cell: Figure 1 Stock Chart
fig_counter += 1
p_rcap = right_c.paragraphs[0]
p_rcap.paragraph_format.space_before = Pt(0)
p_rcap.paragraph_format.space_after = Pt(2)
r_rcap = p_rcap.add_run("Figure 1 — AstraZeneca (NYSE: AZN) 2-Year Price Performance vs. Benchmarks")
r_rcap.font.name = "Calibri"; r_rcap.font.size = Pt(8.5); r_rcap.font.bold = True; r_rcap.font.color.rgb = NAVY_RGB
p_rimg = right_c.add_paragraph()
p_rimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_rimg.paragraph_format.space_before = Pt(0); p_rimg.paragraph_format.space_after = Pt(1)
p_rimg.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.30))
p_rsrc = right_c.add_paragraph()
p_rsrc.paragraph_format.space_before = Pt(0); p_rsrc.paragraph_format.space_after = Pt(0)
r_rs = p_rsrc.add_run("Source: Yahoo Finance daily closes (2024-11-29 to 2026-11-27, 1:1 Ordinary Share basis).")
r_rs.font.name = "Calibri"; r_rs.font.size = Pt(7); r_rs.font.italic = True; r_rs.font.color.rgb = MUTED_RGB

# Thesis Headline Bar
t_bar = doc.add_table(rows=1, cols=1)
t_bar.alignment = WD_TABLE_ALIGNMENT.CENTER
cb = t_bar.cell(0, 0)
cb.width = Inches(7.0)
set_cell_bg(cb, SUB_HEX)
set_cell_margins(cb, top=40, bottom=40, left=75, right=75)
pb = cb.paragraphs[0]
pb.paragraph_format.space_before = Pt(0); pb.paragraph_format.space_after = Pt(0)
rb_h = pb.add_run(f"INITIATING COVERAGE — {RATING} ($201 PT) | ELITE MULTI-MODALITY R&D COMPOUNDER APPROACHING FAIR VALUE")
rb_h.font.name = "Calibri"; rb_h.font.size = Pt(9.5); rb_h.font.bold = True; rb_h.font.color.rgb = NAVY_RGB

# Page 1 Quantified Thesis Bullets (4 concise institutional ■ bullets)
p1_bullets = [
    "**Initiating at HOLD with a $201.00 12-Month Price Target (+9.4% price upside; +11.2% total return).** Following its February 2, 2026 NYSE Harmonised Direct Listing (1:1 Ordinary Shares), AstraZeneca trades at $183.69 (14.6x LTM EBITDA / 16.4x FY27E Core P/E), broadly aligned with global large-cap pharma peer medians (14.1x / 16.9x). Our blended target weights Perpetuity DCF ($204.75, 40%), Exit Multiple DCF ($221.90, 20%), EV/EBITDA Comps ($184.80, 20%), and Forward P/E Comps ($189.81, 20%), corroborated by a $198.61 probability-weighted expected value. Pullbacks toward $165–$174 would create a compelling Buy entry.",
    "**Unrivaled Oncology & Rare Disease diversification puts $80B Ambition 2030 solidly within reach.** Total Revenue grew 8% (+7% CER) in 9M 2026 to $46.88B ($62.38B LTM) despite Farxiga (-12%; Q3 -25%) and Brilinta (-61%) LOEs, powered by Oncology (+18% to $21.89B), R&I (+12% to $7.27B), and Rare Disease (+12% to $7.54B). With zero product >13% of revenue and four 2026 NME approvals (Baxfendy, Etcamah, Klygefa, Amlypave) plus Sonesitatug Vedotin FDA Priority Review (Nov 2026), our Base Case projects **$80.39B FY2030E revenue (6.5% 5Y CAGR)** [ASSUMPTION].",
    "**Margin expansion toward mid-30s Core Operating Margin offset near term by $32B 5-year reinvestment CapEx.** Core Operating Margin expanded +200 bps YoY in 9M 2026 to 34.9% (Reported IFRS 25.2%, reflecting $3.72B non-cash intangible amortization). While we model IFRS EBIT margin expanding +710 bps to 30.5% (Core 36.7%) by FY2030E, our DCF deducts both $17.5B PP&E CapEx ($50B U.S. onshoring) and $14.5B recurring intangible licensing additions over FY26E–FY30E while keeping SBC as a real expense, tempering near-term UFCF.",
    "**Balanced risk/reward across 2027 LOE/IRA transition and >$20B Phase III catalyst wave.** Key near-term headwinds include Farxiga EU/US generic erosion, Lynparza's 2027 U.S. LOE (Jan 2027 ANDA trial), Calquence's Jan 2027 IRA MFP, China VBP, and Pascal Soriot succession planning. Conversely, upside triggers include Baxfendy's $5B+ hypertension launch, Sone-Ve FDA approval, Datroway/Sone-Ve + Summit ivonescimab ADC-IO combinations, and oral obesity (AZD5004) Phase IIb/III readouts.",
]
for btxt in p1_bullets:
    add_bullet_para(doc, btxt, bullet="■ ", space_after=3, size=8.4)

# Page 1 Financial & Valuation Summary Table (FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E)
p_ft = doc.add_paragraph()
p_ft.paragraph_format.space_before = Pt(3); p_ft.paragraph_format.space_after = Pt(2)
r_ft = p_ft.add_run("Financial & Valuation Summary ($M, except per-share data; IFRS Reported & Core Non-IFRS Separated)")
r_ft.font.name = "Calibri"; r_ft.font.size = Pt(8.5); r_ft.font.bold = True; r_ft.font.color.rgb = NAVY_RGB

p1_cols = [4, 5, 6, 7, 8, 9]  # FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E
p1_hdrs = ["Metric ($M / $/sh)", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E"]
def p1_row(lbl, ws, r, fn):
    return [lbl] + [fn(ws.cell(r, c).value) for c in p1_cols]

p1_rows = [
    p1_row("Total Revenue ($M)", ws_is, 7, fmt_m),
    p1_row("Revenue YoY Growth (%)", ws_is, 8, fmt_pct),
    p1_row("IFRS Gross Margin (%)", ws_is, 11, fmt_pct),
    p1_row("Reported IFRS EBIT ($M)", ws_is, 18, fmt_m),
    p1_row("Core Operating Profit (Non-IFRS, $M)", ws_is, 48, fmt_m),
    p1_row("Core Operating Margin (%)", ws_is, 49, fmt_pct),
    p1_row("Reported EBITDA ($M)", ws_is, 40, fmt_m),
    p1_row("Reported Diluted EPS ($)", ws_is, 33, fmt_p),
    p1_row("Core Diluted EPS (Non-IFRS, $)", ws_is, 51, fmt_p),
    ["P/E on Core Diluted EPS (x)"] + [fmt_x(CURR_PX / float(ws_is.cell(51, c).value)) for c in p1_cols],
    ["EV / Reported EBITDA (x)"] + [fmt_x((EV_CURR * 1000.0) / float(ws_is.cell(40, c).value)) for c in p1_cols],
]
add_styled_table(doc, p1_hdrs, p1_rows, col_widths=[2.2, 0.8, 0.8, 0.8, 0.8, 0.8, 0.8], bold_rows=[0, 4, 8], highlight_rows=[8], font_size=7.6)

# ===========================================================================
# PAGE 2: TABLE OF CONTENTS
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "Table of Contents", level=1)
p_toc = doc.add_paragraph()
r_toc = p_toc.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
p_toc_n = doc.add_paragraph()
r_tn = p_toc_n.add_run("(Right-click → Update Field in Microsoft Word, or view automatically rendered table of contents in exported PDF.)")
r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8); r_tn.font.italic = True; r_tn.font.color.rgb = MUTED_RGB

# ===========================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "1. Investment Thesis & Risks", level=1)
add_sec_heading(doc, "Investment Thesis — Quality Compounder Priced Near Fair Value (HOLD, $201 PT)", level=2)
add_body_para(doc,
    "We initiate coverage of AstraZeneca PLC (NYSE / LSE / STO: AZN) with a **HOLD** rating and a **12-month Price Target of $201.00 per Ordinary Share**, implying **+9.4% capital appreciation** (+11.2% total return including a projected ~$3.30/share FY2026E dividend, 1.8% yield) from the November 27, 2026 NYSE close of $183.69. Following the February 2, 2026 Harmonised Listing Structure that unified trading into 1:1 Ordinary Shares across NYSE, LSE, and Nasdaq Stockholm, AstraZeneca stands as Europe's premier biopharmaceutical franchise and one of the most balanced growth engines in global healthcare. Yet at 14.6x LTM EV/EBITDA and 16.4x FY2027E Core P/E—in line with large-cap innovative peers Novartis (13.7x / 15.5x), Roche (14.5x / 18.2x), and Merck (13.3x / 15.8x)—near-term upside falls short of our +15.0% Buy hurdle."
)

thesis_pillars = [
    ("Pillar 1 — Portfolio Diversity Absorbs 2026–2027 LOEs on the Path to $80B by 2030:",
     "Unlike peers facing concentrated single-product cliffs (e.g., Merck's Keytruda in 2028), no individual AstraZeneca medicine exceeds 13% of 9M 2026 revenue. Even as Farxiga declined -12% in 9M 2026 (-25% in Q3; U.S. -71% on U.S. LOE and IRA Round 1 MFP) and Brilinta fell -61%, Total Revenue still expanded +8% actual (+7% CER) to $46,881M ($62,384M LTM), driven by Oncology (+18%), R&I (+12%), and Rare Disease (+12%). Four new NME approvals in 9M 2026 (Baxfendy, Etcamah, Klygefa, Amlypave) plus Sonesitatug Vedotin's November 2026 FDA Priority Review anchor our Base Case projection of **$80.39B FY2030E revenue (6.5% 5Y CAGR)** [ASSUMPTION]."),
    ("Pillar 2 — Best-in-Class Multi-Modality Oncology & ADC Moat:",
     "Oncology reached $21.89B in 9M 2026 (46.7% of Group), propelled by Tagrisso ($5.86B, +10%, patents to 2032–2035), Imfinzi ($5.54B, +28% on perioperative GI/GU/SCLC launches), Calquence ($3.01B, +18%), and Enhertu ($2.69B AZN revenue, +36%, newly approved in EU 1L and early HER2+ breast cancer). Strategically, AstraZeneca's October 2026 $2.0B (~12%) equity stake in Summit Therapeutics and clinical collaborations pairing Datroway and wholly-owned Sonesitatug Vedotin with PD-1/VEGF bispecific ivonescimab neutralize a major IO threat and position AstraZeneca at the center of next-generation solid-tumor standards of care."),
    ("Pillar 3 — Alexion Rare Disease Durability & Baxfendy's $5B+ CVRM Wave 2:",
     "Alexion's Rare Disease franchise ($7.54B in 9M 2026, +12%) successfully migrated patients from Soliris (-25%) to Ultomiris ($4.02B, +16%, newly FDA-approved in IgA Nephropathy in Oct 2026) and expanded with simultaneous November 16, 2026 U.S. and EU approvals of once-weekly subcutaneous Klygefa (gefurulimab) in gMG alongside rapid Strensiq growth (+38%). In CVRM, FDA approval (May 2026) and EU CHMP positive opinion (Nov 2026) for first-in-class aldosterone synthase inhibitor Baxfendy (baxdrostat) establish a $5B+ peak revenue pillar to replace Farxiga post-2027."),
    ("Pillar 4 — Margin Expansion Balanced Against Heavy 2026–2030 Reinvestment CapEx:",
     "High-margin Oncology, Rare Disease, and Alliance Revenue ($2.81B in 9M 2026, +33%) lifted 9M 2026 Core Operating Margin +200 bps YoY to 34.9% (Reported IFRS 25.2%). We forecast IFRS EBIT margin expanding from 23.4% (FY25A) to 30.5% (FY30E) and Core Operating Margin reaching 36.7%. However, AstraZeneca's $50B U.S. manufacturing onshoring program (tariff shield) and ~$3B/yr pipeline licensing additions require **$32.0B of combined PP&E and intangible CapEx over FY26E–FY30E**, constraining near-term UFCF and resulting in a balanced $204.75 Perpetuity DCF / $201.00 blended target."),
]
for h_p, b_p in thesis_pillars:
    add_body_para(doc, f"**{h_p}** {b_p}")

add_chart(doc, "chart_02_revenue_growth.png",
          "AstraZeneca Total Revenue Trajectory & Path to $80B Ambition 2030 (FY23A–FY30E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

add_sec_heading(doc, "Key Investment Risks & Disconfirming Evidence", level=2)
add_body_para(doc,
    "Our HOLD stance reflects an honest weighing of material downside risks against AstraZeneca's scientific excellence. Full categorized risk analysis (10 risks across Company-Specific, Industry/Market, Financial, and Macroeconomic dimensions) appears in Section 2.9 below; the four primary thesis-breakers warranting close monitoring are: (1) steeper-than-modeled **Farxiga EU/CN LOE (2027–2028)** and **Lynparza U.S. LOE (Jan 2027 ANDA trial)** combined with **Calquence's January 2027 IRA MFP**; (2) **late-stage clinical attrition**, as illustrated in 2026 by *Wainua* (*CARDIO-TTRansform*), *Etcamah* (*SERENA-4*), and *volrustomig* (*eVOLVE-Lung02*); (3) **China regulatory/VBP and geopolitical risks** ($6.8B LTM revenue, 11.6% of Group) plus potential U.S. Section 232 pharmaceutical tariffs; and (4) **CEO succession risk** around Sir Pascal Soriot (age 67, tenure since 2012)."
)

# ===========================================================================
# SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INTERSPERSED CHARTS)
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "2. Company Overview & Fundamental Analysis (Company 101)", level=1)

# Parse Task 1 Markdown into sections (1 through 9; Section 10 Data Sources goes to Appendix B)
t1_raw = TASK1_MD.read_text(encoding="utf-8")
sec_splits = re.split(r'\n## (\d+\.\s+[^\n]+)\n', t1_raw)
# sec_splits = [preamble, title1, body1, title2, body2, ...]
t1_sections = {}
for idx in range(1, len(sec_splits) - 1, 2):
    t1_sections[sec_splits[idx].strip()] = sec_splits[idx + 1].strip()

# Map inline Task 4 charts to follow specific Company 101 subsections!
section_charts = {
    "1. COMPANY OVERVIEW": [
        ("chart_03_revenue_by_product_stacked_area.png",
         "Total Revenue by Therapy Area Stacked Area (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F Note 2, Q3 2026 Form 6-K Table 5, internal Base Case model [ASSUMPTION]."),
    ],
    "4. PRODUCTS, THERAPY AREAS & R&D PIPELINE": [
        ("chart_05_top_medicines_9m2026.png",
         "Top 12 Individual Medicines — 9M 2026 Product Revenue & YoY Growth",
         "AstraZeneca Q3 & 9M 2026 Form 6-K (filed 2026-10-30, Table 5)."),
        ("chart_06_alliance_revenue_scaling.png",
         "High-Margin Alliance Revenue Growth & Share of Total Revenue (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F Note 2, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION]."),
        ("chart_07_patent_expiry_runway.png",
         "Key Marketed Portfolio Patent Exclusivity Runway (2026–2038+)",
         "AstraZeneca FY2025 Form 20-F (Item 4, Patent Expiries as at Feb 10, 2026) & 2026 approvals."),
    ],
    "5. CUSTOMERS, GEOGRAPHIC MIX & GO-TO-MARKET": [
        ("chart_04_revenue_by_geography_stacked_bar.png",
         "Total Revenue by Geographic Region Stacked Bar (FY2023A–FY2030E)",
         "AstraZeneca FY2025 Form 20-F pp.31–33, Q3 2026 Form 6-K Table 6, internal Base Case model [ASSUMPTION]."),
    ],
}

for sec_title, sec_body in t1_sections.items():
    if sec_title.startswith("10."):
        continue  # Data sources rendered with clickable hyperlinks in Appendix B
    # Format heading cleanly as 2.1, 2.2, ...
    num_m = re.match(r'^(\d+)\.\s+(.*)', sec_title)
    clean_title = f"2.{num_m.group(1)} {num_m.group(2).title()}" if num_m else sec_title
    clean_title = clean_title.replace("R&d", "R&D").replace("(Tam)", "(TAM)").replace("80 Billion", "$80 Billion")
    add_sec_heading(doc, clean_title, level=2)
    render_md_section(doc, sec_body)
    if sec_title in section_charts:
        for cf, ct, cs in section_charts[sec_title]:
            add_chart(doc, cf, ct, cs)

# ===========================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", level=1)

add_sec_heading(doc, "3.1 Historical Financial Performance & IFRS vs. Core Profitability", level=2)
add_body_para(doc,
    "Between FY2023A and FY2025A, AstraZeneca compounded Total Revenue at **13.2% annually** ($45,811M → $58,739M), accelerating further to **$62,384M on an LTM Q3 2026 basis** (+8% actual / +7% CER in 9M 2026). Reported IFRS Gross Margin expanded from 81.95% in FY2023A to **81.90% in FY2025A** and **82.62% in 9M 2026** as Oncology, Rare Disease, and high-margin Alliance Revenue ($3,067M in FY2025, +39%; $2,806M in 9M 2026, +33%) more than offset Farxiga LOE and China VBP pricing pressure."
)
add_body_para(doc,
    "**Explicit IFRS vs. Core (Non-IFRS) Separation:** Investors must evaluate AstraZeneca's earnings power on both an IFRS Reported and Core (Non-IFRS) basis. In FY2025A, Reported IFRS Operating Profit rose +37.4% YoY to **$13,743M (23.4% margin)** and Reported Diluted EPS jumped +45.3% to **$6.54**. The ~$4.74B gap to **Core Operating Profit of $18,478M (31.5% margin; Core Basic EPS $9.16)** consisted primarily of **$4,327M in acquired intangible asset amortization and impairments** (chiefly Alexion and acquired oncology IP), $237M restructuring, and $171M acquisition/legal items. In 9M 2026, Core Operating Margin expanded +200 bps YoY to **34.9%** ($16,365M; Core EPS $8.00, +14% YoY), validating management's mid-30s margin trajectory. Crucially, our financial model keeps **Stock-Based Compensation ($719M in FY2025A; ~1.2% of revenue)** fully expensed inside EBIT and deducts recurring pipeline intangible CapEx in UFCF."
)

# Extracted Full Income Statement Table (FY23A–FY30E)
IS_COLS = [3, 4, 5, 6, 7, 8, 9, 10, 11]
is_hdrs = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM Q3", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
def tbl_row(lbl, ws, r, fn, cols=IS_COLS):
    return [lbl] + [fn(ws.cell(r, c).value) for c in cols]

is_rows = [
    tbl_row("Total Revenue", ws_is, 7, fmt_m),
    tbl_row("  YoY Growth (%)", ws_is, 8, fmt_pct),
    tbl_row("Cost of Sales", ws_is, 9, fmt_m),
    tbl_row("Gross Profit (IFRS)", ws_is, 10, fmt_m),
    tbl_row("  Gross Margin (%)", ws_is, 11, fmt_pct),
    tbl_row("Distribution Expense", ws_is, 12, fmt_m),
    tbl_row("R&D Expense", ws_is, 13, fmt_m),
    tbl_row("SG&A Expense", ws_is, 15, fmt_m),
    tbl_row("Other Operating Inc/(Exp)", ws_is, 17, fmt_m),
    tbl_row("Reported IFRS EBIT", ws_is, 18, fmt_m),
    tbl_row("  IFRS EBIT Margin (%)", ws_is, 19, fmt_pct),
    tbl_row("Net Finance & JV Items", ws_is, 23, lambda x: ""),  # compute inline below
    tbl_row("Profit Before Tax (EBT)", ws_is, 23, fmt_m),
    tbl_row("Income Tax Expense", ws_is, 24, fmt_m),
    tbl_row("Net Income (Parent)", ws_is, 28, fmt_m),
    tbl_row("Reported Diluted EPS ($)", ws_is, 33, fmt_p),
    tbl_row("Total D&A & Impairment", ws_is, 39, fmt_m),
    tbl_row("Reported EBITDA", ws_is, 40, fmt_m),
    tbl_row("  EBITDA Margin (%)", ws_is, 41, fmt_pct),
    tbl_row("Core Operating Profit", ws_is, 48, fmt_m),
    tbl_row("  Core Operating Mgn (%)", ws_is, 49, fmt_pct),
    tbl_row("Core Diluted EPS ($)", ws_is, 51, fmt_p),
]
# Fix Net Finance & JV row cleanly
is_rows[11] = ["Net Finance & JV Items"] + [
    fmt_m(float(ws_is.cell(20, c).value or 0) + float(ws_is.cell(21, c).value or 0) + float(ws_is.cell(22, c).value or 0))
    for c in IS_COLS
]
add_styled_table(doc, is_hdrs, is_rows, col_widths=[1.75] + [0.58]*9,
                 bold_rows=[0, 3, 9, 14, 15, 17, 19, 21], highlight_rows=[9, 19, 21], font_size=7.2)

add_chart(doc, "chart_10_margins_ifrs_vs_core.png",
          "Gross Margin, EBITDA Margin, and IFRS vs. Core Operating Margin (FY2023A–FY2030E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_11_opex_leverage_rd_sga.png",
          "R&D Reinvestment & SG&A Operating Leverage (FY2023A–FY2030E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_12_eps_reported_vs_core.png",
          "Reported IFRS vs. Core (Non-IFRS) Diluted EPS Compounding (FY2023A–FY2030E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

add_sec_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
add_body_para(doc,
    "Our 5-year Base Case forecast (`Case = 2` in `AZN_Financial_Model_2026-11-28.xlsx`) builds revenue bottom-up across all six disclosed Therapy Areas and reconciles identically (`$0` variance) to Geographic revenue:"
)
assump_bullets = [
    "**Therapy Area Revenue Drivers [ASSUMPTION]:** Oncology compounds at **9.9% 5Y CAGR** ($25.62B FY25A → **$41.02B FY30E**, 51.0% of Group) led by *Tagrisso*, *Imfinzi*, *Enhertu*, *Datroway*, *Etcamah*, and *Sone-Ve*, absorbing *Lynparza* 2027 U.S. LOE and *Calquence* 2027 IRA MFP. CVRM troughs in FY2026E–FY2027E (-13.0% / -8.0%) on *Farxiga* LOE before recovering (+1.0% / +3.5% / +4.5% in FY28E–FY30E) as *Baxfendy* scales toward $3.5B–$4.5B. R&I compounds at **7.8% CAGR** ($8.87B → $12.90B) and Rare Disease at **7.8% CAGR** ($9.13B → $13.28B on *Ultomiris* IgAN + *Klygefa* + *Strensiq*). Consolidated Total Revenue reaches **$62.82B in FY2026E (+6.9%)** and **$80.39B in FY2030E (6.5% 5Y CAGR)**.",
    "**Gross Margin & OpEx Leverage [ASSUMPTION]:** IFRS Gross Margin expands +130 bps from 81.9% (FY25A) to **83.2% (FY30E)** on Oncology/Rare Disease/Alliance Revenue mix shift (Alliance Revenue rising from 5.2% to 9.5% of Total Revenue). R&D remains elevated at **24.2% → 23.2% of revenue** ($15.2B → $18.7B) to fund 25+ Phase III programs, while SG&A leverages -490 bps from 33.9% (FY25A) to **29.0% (FY30E)** as acquired intangible amortization gradually declines as a share of revenue. Resulting IFRS EBIT margin expands +710 bps to **30.5%** (Core Operating Margin **36.7%**).",
    "**Capital Intensity, Working Capital & Cash Conversion [ASSUMPTION]:** To reflect AstraZeneca's $50B U.S. manufacturing onshoring buildout and ongoing external innovation licensing, we model **PP&E CapEx at 5.2% → 4.5% of revenue** ($17.5B cumulative FY26E–FY30E) PLUS **recurring Intangible / Pipeline Additions at 4.8% → 3.5% of revenue** ($14.5B cumulative). DSO improves modestly from 94 days to 86 days, DIO normalizes from 225 days to 195 days, and Cash Tax Rate averages 19.7% (within management's 18%–22% Core Tax guidance). Progressive annual dividends grow ~4% annually ($5.12B → $5.99B), while EBT share purchases offset 100% of SBC dilution (keeping diluted shares stable at 1,561.1M).",
]
for ab in assump_bullets:
    add_bullet_para(doc, ab)

# Revenue Model Summary Table (Therapy Area & Geography)
rev_rows = [
    tbl_row("Oncology", ws_rev, 7, fmt_m),
    tbl_row("CVRM", ws_rev, 8, fmt_m),
    tbl_row("Respiratory & Immunology", ws_rev, 9, fmt_m),
    tbl_row("Infectious Disease / V&I", ws_rev, 10, fmt_m),
    tbl_row("Rare Disease (Alexion)", ws_rev, 11, fmt_m),
    tbl_row("Other Medicines", ws_rev, 12, fmt_m),
    tbl_row("Total Revenue (Therapy Area)", ws_rev, 14, fmt_m),
    tbl_row("United States", ws_rev, 26, fmt_m),
    tbl_row("Emerging Markets ex-China", ws_rev, 27, fmt_m),
    tbl_row("China", ws_rev, 28, fmt_m),
    tbl_row("Europe", ws_rev, 29, fmt_m),
    tbl_row("Established RoW (incl. Japan)", ws_rev, 30, fmt_m),
    tbl_row("Total Revenue (Geography)", ws_rev, 32, fmt_m),
    tbl_row("Reconciliation Check (= 0)", ws_rev, 33, fmt_m),
]
add_styled_table(doc, ["Revenue Model ($M)"] + is_hdrs[1:], rev_rows, col_widths=[1.75] + [0.58]*9,
                 bold_rows=[6, 12, 13], highlight_rows=[6, 12], font_size=7.2)

add_chart(doc, "chart_13_free_cash_flow.png",
          "Operating Cash Flow, Traditional FCF & Pipeline-Adjusted Economic FCF (FY2023A–FY2030E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_14_capital_allocation.png",
          "Capital Deployment (PP&E, Pipeline Intangibles, Dividends) vs. Operating Cash Flow",
          "AstraZeneca FY2025 Form 20-F, internal Base Case model [ASSUMPTION].")
add_chart(doc, "chart_15_balance_sheet_deleveraging.png",
          "Gross Debt, Cash & Net Debt / EBITDA Deleveraging Trajectory (FY2023A–FY2030E)",
          "AstraZeneca FY2025 Form 20-F, Q3 2026 Form 6-K, internal Base Case model [ASSUMPTION].")

add_sec_heading(doc, "3.3 Bear / Base / Bull Scenario Analysis", level=2)
add_body_para(doc,
    "Our integrated workbook includes a single workbook-wide `Case` selector (`Scenarios!C4`: 1=Bear, 2=Base, 3=Bull) driving all operating statements, free cash flow, and DCF valuation simultaneously. Toggling `Case` across all three scenarios verifies clean accounting integrity (`Balance Check = $0` in every period across all cases) and frames a symmetric risk/reward distribution around our $201.00 Base Case target:"
)
sc_tbl_hdrs = ["Scenario Metric [ASSUMPTION]", "Bear Case (Case=1)", "Base Case (Case=2)", "Bull Case (Case=3)"]
sc_tbl_rows = [
    ["Assigned Probability Weight", "25%", "55%", "20%"],
    ["FY2026E Total Revenue ($M)", "$61,348", "$62,820", "$63,995"],
    ["FY2030E Total Revenue ($M)", "$70,736", "$80,388", "$88,363"],
    ["FY2025A–FY2030E Revenue CAGR", "3.8%", "6.5%", "8.5%"],
    ["FY2030E IFRS Operating Margin", "25.7%", "30.5%", "33.5%"],
    ["FY2030E Core Operating Margin", "32.0%", "36.7%", "39.6%"],
    ["Terminal Growth Rate (g) / Exit Mult.", "2.00% / 12.0x", "2.50% / 14.0x", "3.00% / 16.0x"],
    ["DCF Perpetuity Implied Share Price", "$134.96 (-26.5%)", "$204.75 (+11.5%)", "$275.09 (+49.8%)"],
    ["DCF Exit Multiple Implied Share Price", "$147.77 (-19.6%)", "$221.90 (+20.8%)", "$297.08 (+61.7%)"],
    ["Blended 12M Implied Target Price", "$151.17 (-17.7%)", "$201.20 (+9.5%)", "$250.81 (+36.5%)"],
]
add_styled_table(doc, sc_tbl_hdrs, sc_tbl_rows, col_widths=[2.5, 1.5, 1.5, 1.5], bold_rows=[2, 7, 9], highlight_rows=[9], font_size=8.0)

add_chart(doc, "chart_16_scenario_comparison.png",
          "Bear / Base / Bull Scenario Comparison — FY2030E Revenue & Implied Target Price",
          "Audited AZN_Financial_Model_2026-11-28.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].")

# ===========================================================================
# SECTION 4: VALUATION ANALYSIS
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "4. Valuation Analysis", level=1)

# Render Task 3 Valuation Analysis sections seamlessly with extracted Excel tables + charts!
t3_raw = TASK3_MD.read_text(encoding="utf-8")
t3_splits = re.split(r'\n## (\d+\.\s+[^\n]+)\n', t3_raw)
t3_secs = {t3_splits[i].strip(): t3_splits[i+1].strip() for i in range(1, len(t3_splits)-1, 2)}

add_sec_heading(doc, "4.1 Weighted Average Cost of Capital (WACC — 7.84%)", level=2)
render_md_section(doc, t3_secs.get("2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", ""))

add_sec_heading(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Sensitivity Analysis", level=2)
render_md_section(doc, t3_secs.get("3. DISCOUNTED CASH FLOW (DCF) VALUATION", ""))

add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
          "DCF Sensitivity 2-Way Heatmap (WACC × Terminal Growth Rate g, $/Share)",
          "Audited AZN_Financial_Model_2026-11-28.xlsx (DCF tab live SUMPRODUCT grid, Base Case).")

add_sec_heading(doc, "4.3 Comparable Company Analysis (8 Global Large-Cap Pharma Peers)", level=2)
add_body_para(doc,
    "We benchmark AstraZeneca against 8 global large-cap innovative biopharmaceutical peers (Eli Lilly, Johnson & Johnson, AbbVie, Roche, Merck & Co., Novartis, Novo Nordisk, and Bristol Myers Squibb), with all non-USD financials FX-normalized to USD as of November 27, 2026 (`Comparable Companies` tab):"
)

# Full Comparable Companies Table + Mandatory Max / 75th / Median / 25th / Min Summary!
comp_hdrs = ["Company", "Ticker", "Price ($)", "MCap ($B)", "EV ($B)", "LTM Rev ($B)", "EV/Rev", "EV/EBITDA", "Fwd P/E", "GM %", "OM %"]
comp_rows = []
for r in range(7, 15):
    comp_rows.append([
        str(ws_c.cell(r, 2).value),
        str(ws_c.cell(r, 3).value),
        fmt_p(ws_c.cell(r, 4).value),
        f"${num(ws_c, f'E{r}')/1000:,.1f}",
        f"${num(ws_c, f'G{r}')/1000:,.1f}",
        f"${num(ws_c, f'H{r}')/1000:,.1f}",
        fmt_x(ws_c.cell(r, 12).value),
        fmt_x(ws_c.cell(r, 13).value),
        fmt_x(ws_c.cell(r, 14).value),
        fmt_pct(ws_c.cell(r, 10).value),
        fmt_pct(ws_c.cell(r, 11).value),
    ])
for r in range(16, 21):
    comp_rows.append([
        str(ws_c.cell(r, 2).value), "—", "—",
        f"${num(ws_c, f'E{r}')/1000:,.1f}",
        f"${num(ws_c, f'G{r}')/1000:,.1f}",
        f"${num(ws_c, f'H{r}')/1000:,.1f}",
        fmt_x(ws_c.cell(r, 12).value),
        fmt_x(ws_c.cell(r, 13).value),
        fmt_x(ws_c.cell(r, 14).value),
        fmt_pct(ws_c.cell(r, 10).value),
        fmt_pct(ws_c.cell(r, 11).value),
    ])
# Target AZN row
comp_rows.append([
    "AstraZeneca (Target)", "AZN", fmt_p(ws_c["D22"].value),
    f"${num(ws_c, 'E22')/1000:,.1f}", f"${num(ws_c, 'G22')/1000:,.1f}", f"${num(ws_c, 'H22')/1000:,.1f}",
    fmt_x(ws_c["L22"].value), fmt_x(ws_c["M22"].value), fmt_x(ws_c["N22"].value),
    fmt_pct(ws_c["J22"].value), fmt_pct(ws_c["K22"].value) + "*",
])
add_styled_table(doc, comp_hdrs, comp_rows, col_widths=[1.35, 0.50, 0.62, 0.64, 0.62, 0.65, 0.50, 0.62, 0.52, 0.48, 0.50],
                 bold_rows=[10, 13], highlight_rows=[10, 13], font_size=7.2)
p_cn = doc.add_paragraph()
p_cn.paragraph_format.space_before = Pt(0); p_cn.paragraph_format.space_after = Pt(6)
rcn = p_cn.add_run("*Note: AZN Operating Margin shown as LTM Core Operating Margin (32.8%) for apples-to-apples peer comparability (IFRS Reported LTM Operating Margin: 23.7%); AZN Fwd P/E based on FY2027E Core Diluted EPS ($11.24). Source: Yahoo Finance (2026-11-27) & audited AZN model.")
rcn.font.name = "Calibri"; rcn.font.size = Pt(7.8); rcn.font.italic = True; rcn.font.color.rgb = MUTED_RGB

add_chart(doc, "chart_22_peer_ev_ebitda.png",
          "Comparable Companies — EV / LTM EBITDA vs. Peer Median (2026-11-27)",
          "Yahoo Finance USD-normalized peer data as of 2026-11-27; AZN live model.")
add_chart(doc, "chart_23_peer_pe_vs_margin_scatter.png",
          "Peer Valuation vs. Quality — Forward P/E vs. Gross Margin Scatter",
          "Yahoo Finance USD-normalized peer data (2026-11-27); AZN FY27E Core P/E from audited model.")

add_sec_heading(doc, "4.4 Valuation Summary, Football Field & Catalysts", level=2)
val_hdrs = ["Valuation Methodology", "Low ($)", "Base / Mid ($)", "High ($)", "Weight", "Weighted Base ($)"]
val_rows = []
for r in range(7, 12):
    val_rows.append([
        str(ws_v.cell(r, 2).value), fmt_p(ws_v.cell(r, 3).value), fmt_p(ws_v.cell(r, 4).value),
        fmt_p(ws_v.cell(r, 5).value), fmt_pct(ws_v.cell(r, 6).value, 0), fmt_p(ws_v.cell(r, 7).value)
    ])
val_rows.append([
    "Blended 12M Target Price (Rounded: $201.00 | HOLD)",
    fmt_p(ws_v["C12"].value), fmt_p(ws_v["D12"].value), fmt_p(ws_v["E12"].value),
    fmt_pct(ws_v["F12"].value, 0), fmt_p(ws_v["G12"].value)
])
add_styled_table(doc, val_hdrs, val_rows, col_widths=[2.6, 0.85, 0.95, 0.85, 0.70, 1.05],
                 bold_rows=[5], highlight_rows=[5], font_size=8.0)

add_chart(doc, "chart_32_valuation_football_field.png",
          "Valuation Football Field — DCF, Trading Comps & Scenario Ranges vs. Current & Target Price",
          "Audited AZN_Financial_Model_2026-11-28.xlsx (Valuation Summary tab) & Yahoo Finance (2026-11-27).")

render_md_section(doc, t3_secs.get("6. KEY UPCOMING CATALYSTS & RISKS TO TARGET", ""))

# ===========================================================================
# APPENDICES (A: EXTENDED MODEL TABLES | B: DATA SOURCES | C: DISCLOSURES)
# ===========================================================================
doc.add_page_break()
add_sec_heading(doc, "Appendix A: Extended Financial Model Statements", level=1)

add_sec_heading(doc, "A.1 Consolidated Cash Flow Statement ($M)", level=2)
cf_rows = [
    tbl_row("Net Income (Consolidated)", ws_cf, 7, fmt_m),
    tbl_row("D&A & Impairment", ws_cf, 8, fmt_m),
    tbl_row("Stock-Based Compensation", ws_cf, 9, fmt_m),
    tbl_row("Working Capital & Other Op.", ws_cf, 13, lambda x: ""),
    tbl_row("Operating Cash Flow (CFO)", ws_cf, 14, fmt_m),
    tbl_row("PP&E CapEx", ws_cf, 16, fmt_m),
    tbl_row("Intangible / Pipeline Additions", ws_cf, 17, fmt_m),
    tbl_row("Acquisitions & Other Inv.", ws_cf, 18, fmt_m),
    tbl_row("Investing Cash Flow (CFI)", ws_cf, 19, fmt_m),
    tbl_row("Net Debt Iss. / (Repayment)", ws_cf, 21, lambda x: ""),
    tbl_row("Dividends Paid", ws_cf, 23, fmt_m),
    tbl_row("EBT Shares, Leases & Other Fin.", ws_cf, 24, lambda x: ""),
    tbl_row("Financing Cash Flow (CFF)", ws_cf, 27, fmt_m),
    tbl_row("Ending Cash & Equivalents", ws_cf, 30, fmt_m),
    tbl_row("Traditional FCF (CFO - PP&E)", ws_cf, 33, fmt_m),
    tbl_row("Economic FCF (incl. Intang.)", ws_cf, 35, fmt_m),
]
cf_rows[3] = ["Working Capital & Other Op."] + [fmt_m(sum(float(ws_cf.cell(r, c).value or 0) for r in range(10, 14))) for c in IS_COLS]
cf_rows[9] = ["Net Debt Iss. / (Repayment)"] + [fmt_m(float(ws_cf.cell(21, c).value or 0) + float(ws_cf.cell(22, c).value or 0)) for c in IS_COLS]
cf_rows[11] = ["EBT Shares, Leases & Other Fin."] + [fmt_m(sum(float(ws_cf.cell(r, c).value or 0) for r in (24, 25, 26))) for c in IS_COLS]
add_styled_table(doc, ["Cash Flow Statement ($M)"] + is_hdrs[1:], cf_rows, col_widths=[1.75] + [0.58]*9,
                 bold_rows=[4, 8, 12, 13, 14, 15], highlight_rows=[4, 15], font_size=7.1)

add_sec_heading(doc, "A.2 Consolidated Balance Sheet ($M — Balance Check = $0 Every Period)", level=2)
bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
bs_rows = [
    tbl_row("Cash & Cash Equivalents", ws_bs, 7, fmt_m),
    tbl_row("Trade & Other Receivables", ws_bs, 8, fmt_m),
    tbl_row("Inventories", ws_bs, 9, fmt_m),
    tbl_row("Other Current Assets", ws_bs, 10, fmt_m),
    tbl_row("Total Current Assets", ws_bs, 11, fmt_m),
    tbl_row("PP&E (Net)", ws_bs, 12, fmt_m),
    tbl_row("ROU Assets (IFRS 16)", ws_bs, 13, fmt_m),
    tbl_row("Goodwill", ws_bs, 14, fmt_m),
    tbl_row("Intangible Assets (Net)", ws_bs, 15, fmt_m),
    tbl_row("Other Non-Current Assets", ws_bs, 16, fmt_m),
    tbl_row("TOTAL ASSETS", ws_bs, 18, fmt_m),
    tbl_row("Current Debt & Leases", ws_bs, 19, lambda x: ""),
    tbl_row("Trade & Other Payables", ws_bs, 21, fmt_m),
    tbl_row("Other Current Liabilities", ws_bs, 22, fmt_m),
    tbl_row("Long-Term Debt & Leases", ws_bs, 25, lambda x: ""),
    tbl_row("DTL & Other NC Liabilities", ws_bs, 27, lambda x: ""),
    tbl_row("TOTAL LIABILITIES", ws_bs, 30, fmt_m),
    tbl_row("TOTAL EQUITY (incl. NCI)", ws_bs, 36, fmt_m),
    tbl_row("BALANCE CHECK (A - L - E)", ws_bs, 38, fmt_m),
    tbl_row("Net Debt (incl. Leases)", ws_bs, 45, fmt_m),
]
bs_rows[11] = ["Current Debt & Leases"] + [fmt_m(float(ws_bs.cell(19, c).value or 0) + float(ws_bs.cell(20, c).value or 0)) for c in IS_COLS]
bs_rows[14] = ["Long-Term Debt & Leases"] + [fmt_m(float(ws_bs.cell(25, c).value or 0) + float(ws_bs.cell(26, c).value or 0)) for c in IS_COLS]
bs_rows[15] = ["DTL & Other NC Liabilities"] + [fmt_m(float(ws_bs.cell(27, c).value or 0) + float(ws_bs.cell(28, c).value or 0)) for c in IS_COLS]
add_styled_table(doc, bs_hdrs, bs_rows, col_widths=[1.75] + [0.58]*9,
                 bold_rows=[4, 10, 16, 17, 18, 19], highlight_rows=[10, 17, 18], font_size=7.1)

# Appendix B: Data Sources & References (Clickable Hyperlinks!)
add_sec_heading(doc, "Appendix B: Data Sources & References", level=1)
sources_list = [
    ("Primary SEC Filings (CIK 0000901832)", [
        ("AstraZeneca PLC FY2025 Form 20-F (filed February 24, 2026)", "https://www.sec.gov/Archives/edgar/data/901832/000110465926019130/azn-20251231x20f.htm"),
        ("AstraZeneca PLC Annual Report & Form 20-F Information 2025 — Exhibit 15.1 (filed February 24, 2026)", "https://www.sec.gov/Archives/edgar/data/901832/000110465926019130/azn-20251231xex15d1.htm"),
        ("AstraZeneca PLC Q3 & 9M 2026 Results — Form 6-K (filed October 30, 2026)", "https://www.sec.gov/Archives/edgar/data/901832/000165495426009256/a0835b.htm"),
        ("AstraZeneca PLC Total Voting Rights — Form 6-K (filed November 2, 2026; 1,551,065,237 Ordinary Shares)", "https://www.sec.gov/Archives/edgar/data/901832/000165495426009357/a2825b.htm"),
        ("AstraZeneca PLC Q3 & 9M 2025 Results — Form 6-K (filed November 6, 2025)", "https://www.sec.gov/Archives/edgar/data/901832/000165495425012630/a4030g.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000901832, accessed November 28, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000901832.json"),
    ]),
    ("Company Investor Relations & Regulatory Announcements (2025–2026)", [
        ("AstraZeneca Begins Trading Ordinary Shares Directly on NYSE (February 2, 2026)", "https://www.astrazeneca.com/media-centre/press-releases/2026/astrazeneca-begins-trading-on-NYSE.html"),
        ("Sonesitatug Vedotin Granted FDA Priority Review in CLDN18.2+ Gastric/GEJ Cancer (November 19, 2026)", "https://www.astrazeneca.com/media-centre/press-releases/2026/sonesitatug-vedotin-granted-priority-review-us-for-2nd-later-line-treatment-patients-with-cldn182-positive-advanced-gastric-gej-cancers.html"),
        ("Klygefa (Gefurulimab) Approved in the US & EU for Generalised Myasthenia Gravis (November 16, 2026)", "https://www.astrazeneca.com/media-centre/press-releases/2026/klygefa-gefurulimab-approved-in-the-US.html"),
        ("AstraZeneca 9M & Q3 2026 Results Press Release (October 30, 2026)", "https://www.astrazeneca.com/media-centre/press-releases/2026/9m-and-q3-2026-results.html"),
        ("AstraZeneca H1 & Q2 2026 Results Announcement PDF (July 27, 2026)", "https://www.astrazeneca.com/content/dam/az/PDF/2026/h1q2/H1-and-Q2-2026-results-announcement.pdf"),
    ]),
    ("Market Data & Industry References", [
        ("Yahoo Finance Market Data (NYSE: AZN, Large-Cap Pharma Peers, FX Spot Rates, ^TNX 4.936% as of November 27, 2026)", "https://finance.yahoo.com/quote/AZN"),
        ("CMS Medicare Drug Price Negotiation Program — Round 1 (2026 MFP) & Round 2 (2027 MFP)", "https://www.cms.gov/inflation-reduction-act-and-medicare/medicare-drug-price-negotiation-program"),
    ]),
]
for cat, items in sources_list:
    add_sec_heading(doc, cat, level=2)
    for lbl, url in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"; rb.font.size = Pt(9); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
        add_hyperlink(p, lbl, url)

# Appendix C: MANDATORY Disclosures & Important Disclaimers
add_sec_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
disclosures = [
    ("Draft Status Notice:",
     "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is strictly prohibited from external publication, client distribution, or automated trading execution."),
    ("Not Investment Advice:",
     "This draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Any investment decision must be made independently following full human analyst verification and consideration of individual risk objectives."),
    ("Data Integrity, Accounting Basis & Assumption Disclosures:",
     "All historical financial figures are sourced directly from AstraZeneca PLC's primary SEC Form 20-F and Form 6-K filings (IFRS, USD) cited in Appendix B. Reported (IFRS) and Core (Non-IFRS) profitability metrics are separated and reconciled throughout. Forward financial projections, scenario probabilities, WACC parameters (adjusted beta, ERP, credit spread), and terminal valuation assumptions represent illustrative analyst estimates tagged [ASSUMPTION] subject to human review. Any unverified figure is explicitly labeled [UNSOURCED]."),
    ("Standardized Rating Definitions:",
     "Buy: 12-month expected price return >= +15.0% | Hold: 12-month expected price return between -10.0% and +15.0% | Sell: 12-month expected price return <= -10.0%."),
]
for d_hdr, d_txt in disclosures:
    add_body_para(doc, f"**{d_hdr}** {d_txt}", space_after=5, size=8.8)

# Sign-Off Review Table
add_styled_table(doc,
    ["Review Role", "Assigned Reviewer / Status", "Date"],
    [
        ["Primary Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-28"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "[PENDING]"],
        ["Model Audit Gate (recalc_xlsx.py & validate_dcf.py)", "PASS — 1,396 Live Formulas, 0 Errors, 0 Uncached", "2026-11-28"],
    ],
    col_widths=[2.5, 3.3, 1.2], bold_rows=[2], font_size=8.5
)

doc.save(OUT_DOCX)
print(f"SUCCESS: Assembled {OUT_DOCX} with {fig_counter} embedded 300-DPI charts.")
