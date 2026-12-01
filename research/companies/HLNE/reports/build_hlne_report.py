#!/usr/bin/env python3
"""
Hamilton Lane Incorporated (NASDAQ: HLNE) — Task 5 Institutional DOCX Report Assembler
Produces research/companies/HLNE/reports/HLNE_Initiation_Report_2026-11-30.docx
combining:
  - Page 1: Institutional INITIATING COVERAGE tearsheet (BUY / $117.00 / Figure 1 / 4 bullets / Summary Table)
  - Page 2: Dynamic Word Table of Contents (TOC field)
  - Investment Thesis & Risks (4 quantified pillars + 10 balanced risks across 4 categories)
  - Company 101 (Task 1 prose reformatted cleanly into native Word styles + inline charts)
  - Financial Analysis, Projections & Bear/Base/Bull Scenarios (live openpyxl tables + charts)
  - Valuation Analysis (Up-C/TRA/Investments rigor, WACC, EOY SBC-Expensed DCF, 5x5 Sensitivity, SOTP, 10-Peer Comps, Football Field)
  - Appendices A (Extended Model Tables), B (Clickable Hyperlinked Data Sources), C (Mandatory Disclosures & Sign-Off)

Zero raw markdown tokens left in Word text. All charts embedded at <= 6.0" width.
"""

from pathlib import Path
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR   = Path("research/companies/HLNE")
MODEL_PATH = BASE_DIR / "models/HLNE_Financial_Model_2026-11-30.xlsx"
RES_MD     = BASE_DIR / "reports/HLNE_Research_Document_2026-11-30.md"
VAL_MD     = BASE_DIR / "reports/HLNE_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BASE_DIR / "reports/charts"
OUT_DOCX   = BASE_DIR / "reports/HLNE_Initiation_Report_2026-11-30.docx"

NAVY_HEX   = "1F4E79"
SUBHDR_HEX = "D9E1F2"
STRIPE_HEX = "F5F7FA"
TOTAL_HEX  = "BDD7EE"
RED_HEX    = "C00000"
NAVY_RGB   = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB   = RGBColor(0x22, 0x22, 0x22)
GREY_RGB   = RGBColor(0x59, 0x59, 0x59)
RED_RGB    = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB  = RGBColor(0xFF, 0xFF, 0xFF)

wb     = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rv  = wb["Revenue Model"]
ws_is  = wb["Income Statement"]
ws_bs  = wb["Balance Sheet"]
ws_cf  = wb["Cash Flow Statement"]
ws_sc  = wb["Scenarios"]
ws_w   = wb["WACC"]
ws_dcf = wb["DCF"]
ws_cp  = wb["Comparable Companies"]
ws_vs  = wb["Valuation Summary"]


# ── XML & Styling Helpers ─────────────────────────────────────────────────────
def set_cell_shading(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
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
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_formatted_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly without leaving any raw markdown tokens."""
    # Strip any stray backticks first so zero raw markdown syntax survives
    clean = text.replace("`", "")
    # Split on **...** or *...*
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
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
            r = p.add_run(tok.replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_h1(doc, title: str, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    # Add bottom navy border via XML
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title.upper())
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(14); r.font.color.rgb = NAVY_RGB
    p.style = doc.styles["Heading 1"]
    return p


def add_h2(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.color.rgb = NAVY_RGB
    p.style = doc.styles["Heading 2"]
    return p


def add_h3(doc, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(10); r.font.color.rgb = DARK_RGB
    return p


def add_body(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet(doc, text: str, marker="• ", size=9.5, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    mr = p.add_run(marker)
    mr.bold = True; mr.font.name = "Calibri"; mr.font.size = Pt(size); mr.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)
    return p


def add_chart(doc, fname: str, caption: str, source: str, width_in=5.85):
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8); sr.font.color.rgb = GREY_RGB


def set_table_grid_widths(tbl, col_widths):
    """Set w:tblGrid, w:tblLayout fixed, w:tblW, and every cell w:tcW for LibreOffice & Word."""
    tblPr = tbl._tbl.tblPr
    for tag in ("w:tblLayout", "w:tblW"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    total_dxa = int(round(sum(col_widths) * 1440))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
    tblGrid = tbl._tbl.tblGrid
    if tblGrid is not None:
        for old in list(tblGrid):
            tblGrid.remove(old)
        for w in col_widths:
            tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="{int(round(w * 1440))}"/>'))
    for row in tbl.rows:
        for ci, w in enumerate(col_widths):
            if ci < len(row.cells):
                tcPr = row.cells[ci]._tc.get_or_add_tcPr()
                for old in tcPr.findall(qn("w:tcW")):
                    tcPr.remove(old)
                tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(round(w * 1440))}" w:type="dxa"/>'))


def add_styled_table(doc, headers, rows, col_widths=None, bold_rows=None, highlight_rows=None, source_note=None, font_size=8.2, cell_pad=38):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)
    if col_widths:
        set_table_grid_widths(tbl, col_widths)

    def _set_tcw(cell, w_in):
        tcPr = cell._tc.get_or_add_tcPr()
        for old in tcPr.findall(qn("w:tcW")):
            tcPr.remove(old)
        tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(round(w_in * 1440))}" w:type="dxa"/>'))

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=cell_pad + 10, bottom=cell_pad + 10, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB
        if col_widths and ci < len(col_widths):
            _set_tcw(cell, col_widths[ci])

    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = ri in highlight_rows
        is_b  = ri in bold_rows or is_hi
        bg = TOTAL_HEX if is_hi else (STRIPE_HEX if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(rdata):
            cell = row.cells[ci]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("**", "").replace("`", ""))
            r.bold = is_b
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB
            if col_widths and ci < len(col_widths):
                _set_tcw(cell, col_widths[ci])

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(7.6); sr.font.color.rgb = GREY_RGB
    return tbl


def fmt_m(v):
    if v is None: return "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v):
    if v is None: return "—"
    return f"({abs(v)*100:.1f}%)" if v < 0 else f"{v*100:.1f}%"


def fmt_p(v):
    if v is None: return "—"
    return f"(${abs(v):.2f})" if v < 0 else f"${v:.2f}"


def fmt_x(v):
    if v is None or isinstance(v, str): return str(v or "NM")
    return f"{v:.1f}x"


# ── Helper to Parse Task 1 Markdown Sections Cleanly ──────────────────────────
def parse_md_sections(md_path: Path):
    txt = md_path.read_text(encoding="utf-8")
    sections = {}
    cur = None
    buf = []
    for line in txt.splitlines():
        if line.startswith("## "):
            if cur:
                sections[cur] = "\n".join(buf).strip()
            cur = line[3:].strip()
            buf = []
        elif cur:
            buf.append(line)
    if cur:
        sections[cur] = "\n".join(buf).strip()
    return sections


def render_md_block(doc, md_text: str):
    """Convert markdown prose, ### subheadings, bullet lists, and tables to native Word objects."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_h3(doc, line[4:].strip())
            i += 1
            continue
        if line.startswith("|") and i + 1 < len(lines) and "---" in lines[i + 1]:
            # Parse markdown table
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip("|").split("|")]
            i += 2
            trows = []
            b_rows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(c.startswith("**") for c in raw_cells):
                    b_rows.add(len(trows))
                trows.append([c.replace("**", "").replace("`", "") for c in raw_cells])
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=b_rows, font_size=7.6)
            continue
        if line.startswith("- ") or line.startswith("* "):
            add_bullet(doc, line[2:].strip(), marker="• ")
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), marker=f"{m_num.group(1)}. ")
            i += 1
            continue
        if line.startswith("> "):
            add_body(doc, line[2:].strip(), size=8.8)
            i += 1
            continue
        add_body(doc, line)
        i += 1


# ==============================================================================
# BUILD DOCUMENT
# ==============================================================================
doc = Document()

# Page margins: 0.70" left/right, 0.65" top/bottom -> 7.1" usable width (charts capped at <= 6.0"!)
for sec in doc.sections:
    sec.page_width  = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin    = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.left_margin   = Inches(0.70)
    sec.right_margin  = Inches(0.70)
    sec.different_first_page_header_footer = True

    # Running Header (pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Hamilton Lane Incorporated (NASDAQ: HLNE) — Initiating Coverage | 2026-11-30")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = GREY_RGB

    # Running Footer (pages 2+)
    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
    r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
    add_field(r_pg, "PAGE")
    fr2 = ftr.add_run(" of ")
    fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
    r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
    add_field(r_np, "NUMPAGES")

    # First page footer
    fftr = sec.first_page_footer.paragraphs[0]
    ffr = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED] | Page 1")
    ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.font.color.rgb = RED_RGB

# Base Normal style
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(9.5)
normal.font.color.rgb = DARK_RGB

# ==============================================================================
# PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
# ==============================================================================
# Draft Banner
banner_tbl = doc.add_table(rows=2, cols=1)
banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
banner_tbl.autofit = False
set_table_grid_widths(banner_tbl, [7.1])
c_b1 = banner_tbl.cell(0, 0)
set_cell_shading(c_b1, RED_HEX)
set_cell_margins(c_b1, top=22, bottom=22, left=80, right=80)
p_b1 = c_b1.paragraphs[0]; p_b1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_b1.paragraph_format.space_before = Pt(0); p_b1.paragraph_format.space_after = Pt(0)
rb1 = p_b1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
rb1.bold = True; rb1.font.name = "Calibri"; rb1.font.size = Pt(8.5); rb1.font.color.rgb = WHITE_RGB

c_b2 = banner_tbl.cell(1, 0)
set_cell_shading(c_b2, NAVY_HEX)
set_cell_margins(c_b2, top=42, bottom=42, left=90, right=90)
p_b2 = c_b2.paragraphs[0]
p_b2.paragraph_format.space_before = Pt(0); p_b2.paragraph_format.space_after = Pt(1)
rb2 = p_b2.add_run("INITIATING COVERAGE  |  HAMILTON LANE INCORPORATED (NASDAQ: HLNE)")
rb2.bold = True; rb2.font.name = "Calibri"; rb2.font.size = Pt(12.8); rb2.font.color.rgb = WHITE_RGB
p_b3 = c_b2.add_paragraph()
p_b3.paragraph_format.space_before = Pt(0); p_b3.paragraph_format.space_after = Pt(0)
rb3 = p_b3.add_run("Alternative Asset Management / Private Markets Solutions  |  Report Date: November 30, 2026 (Close: November 27, 2026)  |  SEC CIK: 0001433642")
rb3.font.name = "Calibri"; rb3.font.size = Pt(8.1); rb3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

# Two-column top layout: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
top_tbl = doc.add_table(rows=1, cols=2)
top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
top_tbl.autofit = False
set_table_grid_widths(top_tbl, [2.75, 4.35])
c_left, c_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
set_cell_shading(c_left, STRIPE_HEX)
set_cell_margins(c_left, top=35, bottom=35, left=60, right=55)
set_cell_margins(c_right, top=22, bottom=22, left=45, right=15)

# Populate Rating Box
rating_items = [
    ("Rating:", "BUY", True),
    ("Price (2026-11-27 Close):", "$87.40", True),
    ("12M Price Target:", "$117.00 (+33.9%)", True),
    ("Exp. Total Return (incl. Div.):", "+36.6% ($2.40 / 2.75%)", False),
    ("52-Week Range:", "$71.88 – $155.66", False),
    ("Total Econ. Market Cap:", "$4.87B ($4,873.8M)", False),
    ("Headline Enterprise Value:", "$4.81B ($4,806.3M)", False),
    ("Total Economic Shares:", "55.764M (Class A + B)", False),
    ("Bear / Base / Bull:", "$71 / $117 / $181", False),
    ("WACC / Terminal g:", "10.20% / 3.00%", False),
]
p_rt = c_left.paragraphs[0]
p_rt.paragraph_format.space_before = Pt(0); p_rt.paragraph_format.space_after = Pt(2)
rt_hdr = p_rt.add_run("INVESTMENT SUMMARY")
rt_hdr.bold = True; rt_hdr.font.name = "Calibri"; rt_hdr.font.size = Pt(8.8); rt_hdr.font.color.rgb = NAVY_RGB

for lbl, val, hi in rating_items:
    p = c_left.add_paragraph()
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.1)
    r1 = p.add_run(f"{lbl} ")
    r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = GREY_RGB
    r2 = p.add_run(val)
    r2.bold = True; r2.font.name = "Calibri"; r2.font.size = Pt(8.1 if hi else 7.8)
    r2.font.color.rgb = NAVY_RGB if hi else DARK_RGB

p_an = c_left.add_paragraph()
p_an.paragraph_format.space_before = Pt(3); p_an.paragraph_format.space_after = Pt(0)
ra1 = p_an.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
ra1.italic = True; ra1.font.name = "Calibri"; ra1.font.size = Pt(7.2); ra1.font.color.rgb = GREY_RGB

# Populate Figure 1 on Right (fit comfortably inside 4.35" cell minus margins)
p_f1 = c_right.paragraphs[0]
p_f1.paragraph_format.space_before = Pt(0); p_f1.paragraph_format.space_after = Pt(1.5)
rf1 = p_f1.add_run("Figure 1 - HLNE 24-Month Stock Price Performance vs. S&P 500 & XLF")
rf1.bold = True; rf1.font.name = "Calibri"; rf1.font.size = Pt(8.2); rf1.font.color.rgb = NAVY_RGB
p_img1 = c_right.add_paragraph()
p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_img1.paragraph_format.space_before = Pt(0); p_img1.paragraph_format.space_after = Pt(1)
p_img1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.10))
p_s1 = c_right.add_paragraph()
p_s1.paragraph_format.space_before = Pt(0); p_s1.paragraph_format.space_after = Pt(0)
rs1 = p_s1.add_run("Source: Yahoo Finance (yfinance), daily closes through 2026-11-27.")
rs1.italic = True; rs1.font.name = "Calibri"; rs1.font.size = Pt(7.2); rs1.font.color.rgb = GREY_RGB

# Section Bar
bar_p = doc.add_paragraph()
bar_p.paragraph_format.space_before = Pt(4); bar_p.paragraph_format.space_after = Pt(3)
shd_p = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{SUBHDR_HEX}"/>')
bar_p._p.get_or_add_pPr().append(shd_p)
rb_bar = bar_p.add_run("  INITIATING COVERAGE — BUY ($117 TARGET)  |  CAPITAL-LIGHT EVERGREEN COMPOUNDER AT 12x FRE")
rb_bar.bold = True; rb_bar.font.name = "Calibri"; rb_bar.font.size = Pt(9.0); rb_bar.font.color.rgb = NAVY_RGB

# 4 Quantified Square Bullets on Page 1
P1_BULLETS = [
    "**Initiating at BUY with a $117.00 12-Month Target (+33.9% upside; +36.6% total return incl. 2.75% dividend).** Following a 44% pullback from its 52-week high ($155.66), Hamilton Lane trades at just 12.0x Headline EV / Q2'27 LTM Reported FRE ($399.0M) and 12.3x FY28E Non-GAAP EPS ($7.12)—below both direct solutions peer StepStone (14.1x) and the 10-peer alt-manager median (12.8x). Even after strictly expensing SBC (~6.0% of revenue), applying a 10.20% Gross-Cap WACC (^TNX 4.94%), haircuting $854.6M of GP/tech investments by 20%, and deducting $125.0M PV of TRA obligations, our blended valuation (40% DCF Perp $113.46 / 35% FRE-PRE SOTP $134.36 / 25% Comps $99.66) supports $117.00/sh [ASSUMPTION].",
    "**Evergreen Private Wealth Engine (~$21B AUM, +42% YoY) Drives Superior Fee Rate & Margin Expansion.** Specialized Funds FEAUM grew +25% YoY to $44.5B (52% of $85.9B total FEAUM), lifting blended fee rates +10 bps over four years to 69 bps and propelling H1 FY27 FRE up +34% YoY to $215.2M (52.0% margin). Evergreen net inflows accelerated to $800M in Q2 FY27 ($400M in September alone) with zero gates, reinforced by the Guardian Life partnership (~$5B PE portfolio + $500M/yr x 10 yrs + 2,400+ Park Avenue Securities advisors) and European ELTIF 2.0 distribution.",
    "**Fortress Net-Cash Balance Sheet, $1.59B Carry Backlog & First-Ever Open-Market Buybacks.** HLNE holds $336.2M in unrestricted corporate cash against $268.7M in carrying debt ($67.5M net cash), $854.6M in GP co-investments and tech stakes (with ~$50M Russell Investments cash exit slated for Q1 CY27), and $1.59B in gross unrealized carried interest across 127 vehicles (70% <8 yrs old). Management commenced its first open-market buybacks in Feb 2026 ($70M repurchased across Q4 FY26–H1 FY27) alongside its 9th straight annual dividend hike to $2.40/sh (+11% YoY).",
    "**Key Risks & Disconfirming Watch Items.** Two Evergreen funds generated 33% of FY26 GAAP revenue (10-K Note 2), making NAV performance and retail redemption discipline critical; SBC jumped 4x since FY24 to $50.9M in FY26; the Oct 12, 2026 leadership transition (Hartley Rogers appointed Co-CEO alongside Juan Delgado-Moreira; Erik Hirsch to Executive Co-Chair) warrants execution monitoring; and HLAI's ~74% voting control plus $219.6M nominal TRA liability constrain minority governance (Bear Case: $71/sh).",
]
for b in P1_BULLETS:
    bp = add_bullet(doc, b, marker="■ ", size=8.0, space_after=2.2)
    bp.paragraph_format.line_spacing = 1.06

# Page 1 Bottom Financial & Valuation Summary Table (FY24A–FY28E)
p1_cols = [3, 4, 5, 7, 8]  # FY24A, FY25A, FY26A, FY27E, FY28E
p1_hdrs = ["Summary Metrics ($M, ex. per-sh)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
p1_rows = [
    ["Total Fee-Earning AUM ($B)", *[f"${ws_rv.cell(11, c).value:,.1f}B" for c in p1_cols]],
    ["Management & Advisory Fees ($M)", *[fmt_m(ws_is.cell(6, c).value) for c in p1_cols]],
    ["Total GAAP Revenues ($M)", *[fmt_m(ws_is.cell(9, c).value) for c in p1_cols]],
    ["Reported Pre-Tax FRE (Non-GAAP, $M)", *[fmt_m(ws_rv.cell(45, c).value) for c in p1_cols]],
    ["Economic Pre-Tax FRE (SBC-Exp., $M)", *[fmt_m(ws_rv.cell(48, c).value) for c in p1_cols]],
    ["GAAP Operating Income / EBIT ($M)", *[fmt_m(ws_is.cell(17, c).value) for c in p1_cols]],
    ["GAAP Diluted EPS ($/sh)", *[fmt_p(ws_is.cell(34, c).value) for c in p1_cols]],
    ["Non-GAAP Diluted EPS ($/sh)", *[fmt_p(ws_rv.cell(56, c).value) for c in p1_cols]],
    ["P / Non-GAAP Diluted EPS (at $87.40)", *[fmt_x(87.40 / ws_rv.cell(56, c).value) for c in p1_cols]],
    ["Headline EV / Reported FRE (at $4.81B)", *[fmt_x(4806.3 / ws_rv.cell(45, c).value) for c in p1_cols]],
]
add_styled_table(
    doc, p1_hdrs, p1_rows,
    col_widths=[2.60, 0.90, 0.90, 0.90, 0.90, 0.90],
    bold_rows={2, 3, 4, 6, 7}, highlight_rows={8, 9},
    source_note="Company SEC filings (FY2026 Form 10-K, Q2 FY2027 Form 10-Q/ER), internal draft model [ASSUMPTION]. 'A' = Actual; 'E' = Estimate. FY ends March 31.",
    font_size=7.7, cell_pad=22,
)

# ==============================================================================
# PAGE 2: TABLE OF CONTENTS
# ==============================================================================
add_h1(doc, "Table of Contents", page_break=True)
toc_p = doc.add_paragraph()
toc_p.paragraph_format.space_after = Pt(8)
r_toc = toc_p.add_run()
r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')

# Static executive roadmap table below TOC field so readers see complete structure immediately
roadmap_rows = [
    ["Section 1", "Investment Thesis & Key Risks (4 Pillars + 10 Categorized Risks)"],
    ["Section 2", "Company Overview, History & Strategic Evolution (Company 101)"],
    ["Section 3", "Management Team, Leadership Transition & Corporate Governance"],
    ["Section 4", "Products, Strategies, Evergreen Engine & Fee Architecture"],
    ["Section 5", "Customers, Global Distribution & Go-to-Market"],
    ["Section 6", "Industry Overview, Competitive Landscape & TAM Opportunity"],
    ["Section 7", "Historical Financial Analysis, Projection Assumptions & Scenarios"],
    ["Section 8", "Valuation Analysis (Up-C/TRA Rigor, WACC, DCF, SOTP, 10-Peer Comps)"],
    ["Appendix A", "Extended Financial Statements (IS, BS, CF, Revenue Model — FY23A–FY31E)"],
    ["Appendix B", "Data Sources & Primary Filing References (Clickable Hyperlinks)"],
    ["Appendix C", "Disclosures, Important Disclaimers & Analyst Review Sign-Off"],
]
add_styled_table(doc, ["Report Section", "Coverage Scope"], roadmap_rows, col_widths=[1.4, 5.7], font_size=8.6)

# ==============================================================================
# SECTION 1: INVESTMENT THESIS & RISKS
# ==============================================================================
add_h1(doc, "1. Investment Thesis & Key Risks", page_break=True)
add_h2(doc, "1.1 Core Investment Thesis — Dislocated Capital-Light Private Markets Compounder")
add_body(doc,
    "We initiate coverage of **Hamilton Lane Incorporated (NASDAQ: HLNE)** with a **BUY** rating and a **12-Month Target Price of $117.00** "
    "(+33.9% price upside from the November 27, 2026 close of $87.40; +36.6% expected total return including the $2.40 FY2027E dividend). "
    "Shares have declined 44% from their 52-week high of $155.66 amid sector-wide alternative asset manager multiple compression (with the US 10-Year Treasury at 4.94%), "
    "investor caution around HLNE's October 12, 2026 leadership reshuffle, and scrutiny over rising stock-based compensation ($50.9M in FY26). "
    "At 12.0x Headline EV / Q2'27 LTM Reported FRE ($399.0M) and 12.3x FY28E Non-GAAP EPS ($7.12), the market is valuing Hamilton Lane as a stagnant cyclical fund-of-funds "
    "rather than a premier 51%-FRE-margin solutions and private wealth platform compounding fee-earning AUM at double-digit rates with net cash on its balance sheet."
)

THESIS_PILLARS = [
    ("Pillar 1 — Secular Evergreen Private Wealth Dominance (~$21B AUM, +42% YoY):",
     "Hamilton Lane is an undisputed early winner in the multi-trillion-dollar democratization of private markets. Its Global Evergreen Platform reached nearly $21.0B in AUM as of September 30, 2026 (+42% YoY), posting $800M in Q2 FY27 net inflows ($400M in September alone) with zero historical redemption gates. Unlike captive single-GP retail funds, HLNE's open-architecture GPA, PAF, Private Infrastructure, Private Secondary, and European ELTIF 2.0 funds give advisors instant multi-manager diversification. We conservatively model Evergreen FEAUM compounding at an 18.5% CAGR to $46.0B by FY31E (down from 42% YoY) while normalizing Evergreen FRPR yield to 48 bps (from 78 bps LTM) [ASSUMPTION]."),
    ("Pillar 2 — Mix-Driven Fee Rate Expansion & Closed-End / Insurance Scale ($85.9B FEAUM):",
     "Specialized Funds now represent 51.7% of Total FEAUM ($44.5B, +25% YoY) and 67.1% of Management & Advisory Fees, driving blended management fee rates up 10 bps over four years to 69 bps. Recent 2026 closings—Equity Opportunities VI ($3.8B, +57% vs. Fund V), Infrastructure Opportunities II (~$2.0B), Secondary Fund VII ($1.3B first close), and Venture Capital II ($370M+ first close)—alongside the transformational Guardian Life Insurance partnership (~$5B PE portfolio + $500M/yr for 10 years + 2,400+ Park Avenue Securities advisors) lock in multi-year fee visibility."),
    ("Pillar 3 — Superior Unit Economics, Capital-Light Cash Conversion & Buyback Inflection:",
     "H1 FY27 FRE jumped +34% YoY to $215.2M (52.0% FRE margin), while GAAP Operating Margin stood at 43.7% LTM even after fully expensing $52.3M of SBC. Capital expenditures average just ~1.1% of GAAP revenue, converting >93% of NOPAT into Unlevered Free Cash Flow ($1.95B cumulative FY27E–FY31E UFCF [ASSUMPTION]). Backed by $336.2M in unrestricted cash vs. $268.7M in corporate debt ($67.5M net cash), management initiated its first-ever open-market Class A repurchases in February 2026 ($70M retired in Q4 FY26–H1 FY27) while announcing its 9th consecutive annual dividend increase to $2.40/sh."),
    ("Pillar 4 — Underappreciated $854.6M Balance Sheet Investments & $1.59B Unrealized Carry Backlog:",
     "At $87.40, investors receive $683.7M ($12.26/sh) of haircutted GP co-investments and technology stakes (80% of $854.6M book, including Russell Investments' ~$50M Q1 CY27 cash exit) and $67.5M ($1.21/sh) of net cash—offsetting the $125.0M (-$2.24/sh) PV of TRA liabilities by +$11.23/sh in net balance sheet value. Stripping out net balance sheet value implies the market is paying only ~10.8x LTM Reported FRE (~12.4x SBC-expensed Economic FRE) for HLNE's core operating business, plus a free option on $1.59B in diversified unrealized carried interest (70% <8 years old)."),
]
for hdr_p, txt_p in THESIS_PILLARS:
    add_bullet(doc, f"**{hdr_p}** {txt_p}", marker="■ ", size=9.3)

add_chart(doc, "chart_14_scenario_comparison_rev_fre.png",
          "Figure 14 - Bear / Base / Bull Scenario Valuation & FY28E Non-GAAP EPS Comparison",
          "Internal draft model Scenarios & Valuation Summary tabs [ASSUMPTION].")

# Load Task 1 sections cleanly
t1_secs = parse_md_sections(RES_MD)

add_h2(doc, "1.2 Comprehensive Risk Assessment & Disconfirming Evidence")
if "9. COMPREHENSIVE RISK ASSESSMENT" in t1_secs:
    render_md_block(doc, t1_secs["9. COMPREHENSIVE RISK ASSESSMENT"])

# ==============================================================================
# SECTIONS 2–6: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
# ==============================================================================
add_h1(doc, "2. Company Overview & Strategic History (Company 101)", page_break=True)
add_h2(doc, "2.1 Company Overview")
render_md_block(doc, t1_secs.get("1. COMPANY OVERVIEW", ""))
add_chart(doc, "chart_05_asset_footprint_aum_aua.png",
          "Figure 5 - Hamilton Lane Total Asset Footprint: Discretionary AUM & Non-Discretionary AUA ($B)",
          "HLNE Q4 FY26 & Q2 FY27 Earnings Presentations p.6 & p.17 ($1,080B Sep-26), draft model [ASSUMPTION].")

add_h2(doc, "2.2 Company History & Strategic Evolution")
render_md_block(doc, t1_secs.get("2. COMPANY HISTORY & STRATEGIC EVOLUTION", ""))

add_h1(doc, "3. Management Team & Corporate Governance", page_break=True)
render_md_block(doc, t1_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", ""))
add_chart(doc, "chart_18_upc_ownership_structure.png",
          "Figure 18 - Up-C Structure: Economic Alignment (25% Insiders) vs. Dual-Class Voting Control (74% HLAI Group)",
          "HLNE FY2026 DEF 14A (filed 2026-07-23, p.4 & p.24).")

add_h1(doc, "4. Products, Strategies & Fee Architecture", page_break=True)
render_md_block(doc, t1_secs.get("4. PRODUCTS, STRATEGIES & FEE ARCHITECTURE", ""))
add_chart(doc, "chart_06_feaum_mix_and_evergreen.png",
          "Figure 6 - Fee-Earning AUM Evolution: Evergreen & Specialized Funds Structural Mix Shift ($B)",
          "HLNE Q4 FY26 & Q2 FY27 ER p.7/17, Q2 FY27 Call (Evergreen ~$21B Sep-26), draft model [ASSUMPTION].")
add_chart(doc, "chart_07_blended_fee_rate_expansion.png",
          "Figure 7 - Mix Shift Toward Higher-Fee Specialized & Evergreen Funds Drives Blended Fee Rate Expansion",
          "HLNE Q4 FY26 & Q2 FY27 ER p.7, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_08_unrealized_carry_backlog.png",
          "Figure 8 - Diversified $1.59B Unrealized Carried Interest Backlog Across 127 Vehicles (Sep 2026)",
          "HLNE Q2 FY2027 Earnings Presentation p.11 & p.16 (as of 2026-09-30).")
add_chart(doc, "chart_09_cobalt_and_fee_diversification.png",
          "Figure 9 - Reporting, Monitoring, Data & Analytics (Cobalt LP) Subscription Revenue Growth ($M)",
          "HLNE FY24/FY26 Form 10-K Note 3, Q2 FY27 Form 10-Q (+15.1% YoY H1'27), draft model [ASSUMPTION].")

add_h1(doc, "5. Customers, Global Distribution & Go-to-Market", page_break=True)
render_md_block(doc, t1_secs.get("5. CUSTOMERS, DISTRIBUTION & GO-TO-MARKET", ""))
add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
          "Figure 4 - Revenue by Geography: U.S. vs. International Franchise (59% International Mix)",
          "HLNE FY24/FY26 Form 10-K Note 2 (by client location), internal draft model [ASSUMPTION].")

add_h1(doc, "6. Industry Overview, Competitive Landscape & TAM", page_break=True)
add_h2(doc, "6.1 Global Private Markets Industry Overview")
render_md_block(doc, t1_secs.get("6. INDUSTRY OVERVIEW — GLOBAL PRIVATE MARKETS", ""))
add_chart(doc, "chart_15_private_markets_tam_growth.png",
          "Figure 15 - Global Private Markets TAM & Secular Evergreen Private Wealth Pool Expansion",
          "Preqin, Bain & Company Global PE Report, Hamilton Lane Market Overview, draft estimates [ASSUMPTION].")

add_h2(doc, "6.2 Competitive Landscape & Moat Assessment")
render_md_block(doc, t1_secs.get("7. COMPETITIVE LANDSCAPE", ""))

add_h2(doc, "6.3 Addressable Market Opportunity (TAM / SAM / SOM)")
render_md_block(doc, t1_secs.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", ""))

# ==============================================================================
# SECTION 7: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
# ==============================================================================
add_h1(doc, "7. Financial Analysis, Projections & Scenarios", page_break=True)

add_h2(doc, "7.1 Historical Performance (FY2023A–FY2026A & Q2 FY2027 LTM)")
add_body(doc,
    "Hamilton Lane has delivered one of the cleanest, most consistent top- and bottom-line compounding records in public alternative asset management. "
    "Between FY2023A and FY2026A, Management & Advisory Fees expanded at a **16.3% 3-year CAGR** (from $371.9M to $584.2M), accelerating further to **$633.8M on a Q2'27 LTM basis** "
    "(+18.0% YoY in H1 FY27 to $325.4M). Total GAAP Revenues rose from $528.8M in FY23A to $759.0M in FY26A and **$871.9M Q2'27 LTM** (+30.8% YoY in H1 FY27 to $479.8M), "
    "propelled by Specialized Funds management fees ($420.3M LTM) and Evergreen Fee-Related Performance Revenues (FRPR, surging to $140.3M LTM). "
    "Operating leverage has been equally compelling: Management Reported Pre-Tax FRE more than doubled from $168.8M (FY23A, 45.4% margin) to **$344.5M in FY26A (50.1% margin)** "
    "and **$399.0M Q2'27 LTM (51.2% margin; 52.0% in H1 FY27)**. Critically, even after **strictly expensing Stock-Based Compensation** (which rose from $12.1M in FY24 to $50.9M in FY26 "
    "and $52.3M LTM due to FY25/FY26 performance awards), **Economic Pre-Tax FRE reached $346.7M LTM (44.5% margin)** and **GAAP Operating Income (EBIT) reached $381.0M LTM (43.7% margin)**."
)

add_chart(doc, "chart_02_revenue_and_growth.png",
          "Figure 2 - Hamilton Lane Total GAAP Revenue & YoY Growth Trajectory (FY2023A–FY2031E)",
          "HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
          "Figure 3 - GAAP Revenue Disaggregation by Product & Fee Stream (FY2023A–FY2031E)",
          "HLNE FY24/FY26 Form 10-K Note 3, Q2 FY27 Form 10-Q, internal draft model [ASSUMPTION].")

add_h2(doc, "7.2 Five-Year Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
add_body(doc,
    "Our 5-year Base Case financial model is built bottom-up from Fee-Earning AUM across CSAs, Closed-End Specialized Funds, and the Evergreen Private Wealth Platform, "
    "linking directly into GAAP Income Statement, Balance Sheet, Cash Flow Statement, and Unlevered DCF projections without any hardcoded overrides:"
)
PROJ_BULLETS = [
    "**Fee-Earning AUM & Revenue Drivers:** We project Total FEAUM compounding at a **10.0% 5-year CAGR** from $81.5B (FY26A) to **$131.3B by FY31E** ($90.3B FY27E, $98.7B FY28E). Evergreen FEAUM moderates prudently from +42% YoY today to an **18.5% CAGR** ($21.0B Sep-26 → $46.0B FY31E); Closed-End Specialized Funds grow **10.5%/yr** ($23.5B → $36.9B) backed by Secondary VII, EO VI, Infra II, and VC II; and CSAs grow **3.5%/yr** ($41.5B → $48.5B) aided by Guardian Life. Effective Specialized Funds fee rates hold at **1.01%** (vs. 1.03% LTM) and CSA rates at **0.34%**, while Cobalt LP Data & Analytics grows **13.0%/yr** ($35.8M → $65.9M). Total GAAP Revenues expand at a **13.3% 5-year CAGR** to **$1,419.8M in FY31E**.",
    "**Normalized Incentive Fees & Conservative FRPR Haircut:** Rather than extrapolating H1 FY27's 78 bps annualized Evergreen FRPR spike, we normalize Evergreen FRPR yield to **48 bps** on average Evergreen FEAUM from H2 FY27E onward (88% qualifying as FRPR), and model Drawdown/CSA gross carry at **8.0 bps** of beginning AUM (~$113M–$168M/yr, well supported by HLNE's $1.59B unrealized carry backlog).",
    "**Operating Leverage & Strict SBC Discipline:** Base fee-related compensation scales gradually from 36.0% (FY26A) to **34.5%** of management fees; incentive fee compensation is modeled at **24.0%** of total carry (vs. 21.8% FY26A); G&A scales from 17.4% to **16.5%** of revenue; and **Stock-Based Compensation is held explicitly expensed at 6.0% of GAAP revenue** ($55.6M FY27E → $85.2M FY31E), driving GAAP EBIT margin to a steady **45.7%–46.0%** ($426.5M FY27E → $649.5M FY31E) and Reported FRE margin to **51.4%–52.2%**.",
    "**Capital-Light FCF, Balance Sheet Roll-Forward & Capital Return:** CapEx (FF&E) runs at **1.1% of revenue** ($10.2M–$15.6M/yr), GP co-investment net commitments at **$45.0M/yr**, scheduled debt amortization per FY26 10-K Note 8 (refinancing the $100M Oct-2029 Senior Notes), annual TRA cash payouts at **$16.0M/yr** (amortizing DTA at $18.8M/yr), Class A buybacks at **$50.0M/yr** (offsetting ~0.9% gross annual SBC share issuance so Total Economic Shares gently decline from 55.764M to 55.48M), and dividends growing **+8.0%/yr** from FY27E's $2.40 target to **$3.27/sh by FY31E**.",
]
for b in PROJ_BULLETS:
    add_bullet(doc, b, marker="• ", size=9.2)

add_chart(doc, "chart_10_fre_vs_economic_fre.png",
          "Figure 10 - Management Reported FRE vs. True Economic FRE (SBC Strictly Expensed, FY23A–FY31E)",
          "HLNE FY26 10-K, Q2 FY27 ER p.4/20, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_11_gaap_ebit_and_sbc_trend.png",
          "Figure 11 - GAAP Operating Income (EBIT) Margin & Stock-Based Compensation Intensity",
          "HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q, internal draft model [ASSUMPTION].")
add_chart(doc, "chart_12_ufcf_and_capital_return.png",
          "Figure 12 - Capital-Light Unlevered FCF Conversion (NOPAT vs. UFCF) & Dividend Growth",
          "HLNE Q2 FY27 ER ($2.40 FY27E dividend target), internal draft model [ASSUMPTION].")
add_chart(doc, "chart_13_eps_comparison_nongaap_vs_econ.png",
          "Figure 13 - Per-Share Earnings Trajectory: Management Non-GAAP EPS vs. Core Economic EPS",
          "HLNE Q4 FY26 & Q2 FY27 ER p.20, internal draft model [ASSUMPTION].")

add_h2(doc, "7.3 Balance Sheet Strength, Liquidity & Debt Maturity Profile")
add_body(doc,
    "Hamilton Lane's corporate balance sheet is among the strongest in the alternative asset management industry. As of September 30, 2026 (Q2 FY27 Form 10-Q), "
    "HLNE held **$336.2M in corporate unrestricted cash** (plus $8.3M restricted cash and $3.5M in Consolidated Funds = $348.0M total cash matching SEC XBRL) "
    "against just **$268.7M in corporate carrying debt ($270.6M principal)**—a **net cash position of $67.5M** (0.6x gross debt / LTM FRE). "
    "Corporate debt carries a highly attractive **4.80% weighted-average coupon** across three tranches: $78.1M JPMorgan Term Loan (5.75%, due Jul 2029), "
    "$92.5M 2020 Multi-Draw Facility (3.50% fixed, due Apr 2030), and $100.0M Senior Notes (5.28% fixed, due Oct 2029), plus $100M in undrawn JPMorgan revolver and multi-draw capacity. "
    "Beyond cash, HLNE holds **$854.6M in Corporate Investments** ($626.2M GP fund co-investments, $21.2M fair-value public security, $207.2M technology/strategic stakes) "
    "and **$272.9M in Up-C Deferred Tax Assets** against **$219.6M in nominal TRA liabilities**. Note that HLNE also consolidates certain seeded funds (VIEs) on its GAAP Balance Sheet "
    "($839.4M VIE assets, $18.8M VIE liabilities, $679.4M VIE NCI as of Sep 30, 2026); our economic analysis deconsolidates these VIEs to avoid distorting corporate leverage or EV."
)
add_chart(doc, "chart_16_balance_sheet_investments_and_leverage.png",
          "Figure 16 - Fortress Corporate Balance Sheet: Cash & GP/Tech Investments vs. Debt & TRA ($M)",
          "HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q (deconsolidated corporate view).")
add_chart(doc, "chart_17_debt_maturity_schedule.png",
          "Figure 17 - Corporate Debt Maturity Schedule vs. Unrestricted Cash Liquidity ($M)",
          "HLNE FY2026 Form 10-K Note 8 (p.145) & Q2 FY2027 Form 10-Q Note 7.")

add_h2(doc, "7.4 Scenario Analysis (Bear / Base / Bull — Live Workbook Case Toggle)")
sc_hdrs = ["Scenario Driver / Output [ASSUMPTION]", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)"]
sc_rows = [
    ["Scenario Probability Weight", "20%", "60%", "20%"],
    ["Evergreen FEAUM Annual Growth (FY27E–FY31E)", "9.0%", "18.5%", "26.0%"],
    ["Closed-End Specialized Funds FEAUM Growth", "4.5%", "10.5%", "15.5%"],
    ["CSA FEAUM Annual Growth", "0.5%", "3.5%", "6.5%"],
    ["Evergreen FRPR Yield (% of Avg Evergreen FEAUM)", "0.30%", "0.48%", "0.65%"],
    ["SBC Expense (% of GAAP Revenue, Strictly Expensed)", "7.0%", "6.0%", "5.2%"],
    ["Gross-Cap WACC / Perpetuity Terminal Growth (g)", "10.67% / 2.50%", "10.20% / 3.00%", "9.72% / 3.50%"],
    ["SOTP Multiple (FY28E Economic FRE / Net PRE)", "14.5x / 5.0x", "17.0x / 6.5x", "19.5x / 8.0x"],
    ["Trading Comps Target Multiple (P / FY28E Non-GAAP EPS)", "12.0x", "14.0x", "16.0x"],
    ["FY2028E Non-GAAP Diluted EPS ($/sh)", "$5.08", "$7.12", "$9.35"],
    ["DCF Perpetuity Implied Share Price ($)", "$65.05", "$113.46", "$189.36"],
    ["Alt-Manager FRE/PRE SOTP Implied Price ($)", "$86.05", "$134.36", "$194.19"],
    ["Trading Comps Implied Price ($)", "$60.96", "$99.66", "$149.55"],
    ["Blended 12-Month Target Price ($/sh, Rounded)", "$71.00", "$117.00", "$181.00"],
    ["Implied Price Return vs. $87.40 Close (%)", "(18.8%)", "+33.9%", "+107.1%"],
]
add_styled_table(doc, sc_hdrs, sc_rows, col_widths=[3.2, 1.3, 1.3, 1.3],
                 bold_rows={6, 9, 13, 14}, highlight_rows={13, 14},
                 source_note="Internal draft financial model (Scenarios & Valuation Summary tabs; Bear/Base/Bull verified via recalc_xlsx.py with 0.00 BS checks).",
                 font_size=8.0)

# ==============================================================================
# SECTION 8: VALUATION ANALYSIS (TASK 3 TABLES + CHARTS)
# ==============================================================================
add_h1(doc, "8. Valuation Analysis", page_break=True)
val_secs = parse_md_sections(VAL_MD)

for sec_key, heading in [
    ("1. Up-C Capital Structure, TRA Liability & Balance Sheet Investments Rigor", "8.1 Up-C Capital Structure, TRA & Balance Sheet Investments Rigor"),
    ("2. Discounted Cash Flow (DCF) Analysis — 40% Target Weight", "8.2 Unlevered DCF Valuation (Gross-Cap WACC, EOY Discounting, SBC Expensed)"),
]:
    add_h2(doc, heading)
    if sec_key in val_secs:
        render_md_block(doc, val_secs[sec_key])

add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
          "Figure 28 - Unlevered DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate ($/Share)",
          "Internal draft DCF model (EOY discounting, SBC expensed; Center Base = $113.46 vs. $87.40 close) [ASSUMPTION].",
          width_in=5.4)
add_chart(doc, "chart_29_dcf_and_sotp_bridge.png",
          "Figure 29 - DCF Enterprise-to-Equity Valuation Bridge (Incl. GP/Tech Investments & TRA, $M)",
          "Internal draft DCF model (55.764M Total Economic Shares; Base DCF = $113.46/sh) [ASSUMPTION].")

add_h2(doc, "8.3 Alt-Manager Sum-of-the-Parts (SOTP) Valuation — 35% Target Weight")
render_md_block(doc, val_secs.get("3. Alt-Manager Sum-of-the-Parts (SOTP) Valuation — 35% Target Weight", ""))

add_h2(doc, "8.4 Comparable Company Analysis (10 Alt-Manager Peers) — 25% Target Weight")
render_md_block(doc, val_secs.get("4. Comparable Company Analysis (10 Alt-Manager Peers) — 25% Target Weight", ""))
add_chart(doc, "chart_30_comps_margin_vs_pe.png",
          "Figure 30 - Alternative Asset Manager Comps: LTM GAAP Operating Margin vs. Forward P/E",
          "Yahoo Finance (yfinance) as of 2026-11-27 close; HLNE on FY28E Non-GAAP EPS ($7.12).")
add_chart(doc, "chart_31_peer_forward_pe_bar.png",
          "Figure 31 - Alternative Asset Manager Peer Forward P/E Multiples Comparison",
          "Yahoo Finance (yfinance) as of 2026-11-27 close; HLNE target multiple 14.0x vs. 12.8x peer median.")

add_h2(doc, "8.5 Blended 12-Month Target Price, Football Field & Catalysts")
render_md_block(doc, val_secs.get("5. Blended 12-Month Target Price, Scenarios & Catalysts", ""))
add_chart(doc, "chart_32_valuation_football_field.png",
          "Figure 32 - Hamilton Lane (HLNE) Valuation Football Field Summary ($/Share)",
          "Internal draft Valuation Summary tab & Yahoo Finance (2026-11-27 close) [ASSUMPTION].")

# ==============================================================================
# APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (FY2023A–FY2031E)
# ==============================================================================
add_h1(doc, "Appendix A: Extended Financial Statements (FY2023A–FY2031E)", page_break=True)

ext_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]  # All 10 periods!
ext_hdrs = ["Line Item ($M)", "FY23A", "FY24A", "FY25A", "FY26A", "Q2'27\nLTM", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
ext_w    = [1.90] + [0.52]*10

add_h2(doc, "A.1 Consolidated Income Statement (GAAP) & Non-GAAP FRE Summary")
is_ext_rows = [
    ["Management & Advisory Fees", *[fmt_m(ws_is.cell(6, c).value) for c in ext_cols]],
    ["Incentive Fees (Total)", *[fmt_m((ws_is.cell(7, c).value or 0)+(ws_is.cell(8, c).value or 0)) for c in ext_cols]],
    ["Total GAAP Revenues", *[fmt_m(ws_is.cell(9, c).value) for c in ext_cols]],
    ["Base Compensation & Benefits", *[fmt_m(ws_is.cell(11, c).value) for c in ext_cols]],
    ["Stock-Based Compensation (SBC)", *[fmt_m(ws_is.cell(12, c).value) for c in ext_cols]],
    ["Incentive Fee Compensation", *[fmt_m(ws_is.cell(13, c).value) for c in ext_cols]],
    ["General, Admin & Other", *[fmt_m(ws_is.cell(15, c).value) for c in ext_cols]],
    ["Total Operating Expenses", *[fmt_m(ws_is.cell(16, c).value) for c in ext_cols]],
    ["GAAP Operating Income (EBIT)", *[fmt_m(ws_is.cell(17, c).value) for c in ext_cols]],
    ["GAAP Operating Margin (%)", *[fmt_pct(ws_is.cell(18, c).value) for c in ext_cols]],
    ["GAAP EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(20, c).value) for c in ext_cols]],
    ["Pre-Tax Income (GAAP EBT)", *[fmt_m(ws_is.cell(25, c).value) for c in ext_cols]],
    ["Income Tax Expense", *[fmt_m(ws_is.cell(26, c).value) for c in ext_cols]],
    ["Consolidated Net Income", *[fmt_m(ws_is.cell(28, c).value) for c in ext_cols]],
    ["Net Income Attrib. to HLI", *[fmt_m(ws_is.cell(31, c).value) for c in ext_cols]],
    ["GAAP Diluted EPS ($/sh)", *[fmt_p(ws_is.cell(34, c).value) for c in ext_cols]],
    ["Reported Pre-Tax FRE (Non-GAAP)", *[fmt_m(ws_rv.cell(45, c).value) for c in ext_cols]],
    ["Economic Pre-Tax FRE (SBC-Exp.)", *[fmt_m(ws_rv.cell(48, c).value) for c in ext_cols]],
    ["Non-GAAP Diluted EPS ($/sh)", *[fmt_p(ws_rv.cell(56, c).value) for c in ext_cols]],
    ["Dividend Declared ($/sh)", *[fmt_p(ws_is.cell(35, c).value) for c in ext_cols]],
]
add_styled_table(doc, ext_hdrs, is_ext_rows, col_widths=ext_w,
                 bold_rows={2, 7, 8, 10, 14, 15, 16, 17, 18}, highlight_rows={2, 8, 16, 17},
                 source_note="HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q/ER, internal draft model (HLNE_Financial_Model_2026-11-30.xlsx) [ASSUMPTION].",
                 font_size=6.8)

add_h2(doc, "A.2 Consolidated Balance Sheet Highlights (GAAP)")
bs_ext_rows = [
    ["Total Cash (Corp+Restr+VIE)", *[fmt_m(ws_bs.cell(6, c).value) for c in ext_cols]],
    ["  of which: Corp. Unrestr. Cash", *[fmt_m(ws_bs.cell(39, c).value) for c in ext_cols]],
    ["Fees Receivable", *[fmt_m(ws_bs.cell(7, c).value) for c in ext_cols]],
    ["Corporate Investments (GP/Tech)", *[fmt_m(ws_bs.cell(12, c).value) for c in ext_cols]],
    ["Deferred Tax Assets (Up-C DTA)", *[fmt_m(ws_bs.cell(13, c).value) for c in ext_cols]],
    ["Consol. Funds VIE Inv. & Other", *[fmt_m(ws_bs.cell(15, c).value) for c in ext_cols]],
    ["Total Assets", *[fmt_m(ws_bs.cell(16, c).value) for c in ext_cols]],
    ["Corporate Debt (Carrying)", *[fmt_m(ws_bs.cell(23, c).value) for c in ext_cols]],
    ["TRA Liability (Nominal)", *[fmt_m(ws_bs.cell(24, c).value) for c in ext_cols]],
    ["Total Liabilities", *[fmt_m(ws_bs.cell(27, c).value) for c in ext_cols]],
    ["HLI Stockholders' Equity", *[fmt_m(ws_bs.cell(33, c).value) for c in ext_cols]],
    ["NCI — Consolidated Funds (VIE)", *[fmt_m(ws_bs.cell(34, c).value) for c in ext_cols]],
    ["NCI — Hamilton Lane Advisors LLC", *[fmt_m(ws_bs.cell(35, c).value) for c in ext_cols]],
    ["Total Equity", *[fmt_m(ws_bs.cell(36, c).value) for c in ext_cols]],
    ["Balance Check (Assets-L-E)", *[fmt_m(ws_bs.cell(38, c).value) for c in ext_cols]],
    ["Corporate Net Debt / (Net Cash)", *[fmt_m(ws_bs.cell(41, c).value) for c in ext_cols]],
]
add_styled_table(doc, ext_hdrs, bs_ext_rows, col_widths=ext_w,
                 bold_rows={0, 3, 6, 7, 9, 13, 14}, highlight_rows={6, 13, 14},
                 source_note="HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q, internal draft model [ASSUMPTION]. Balance Check = 0.00 across all periods and cases.",
                 font_size=6.8)

add_h2(doc, "A.3 Consolidated Cash Flow Statement Summary (GAAP)")
cf_ext_rows = [
    ["Consolidated Net Income", *[fmt_m(ws_cf.cell(6, c).value) for c in ext_cols]],
    ["Depreciation & Amortization", *[fmt_m(ws_cf.cell(7, c).value) for c in ext_cols]],
    ["Stock-Based Compensation (SBC)", *[fmt_m(ws_cf.cell(9, c).value) for c in ext_cols]],
    ["Operating Cash Flow (CFO)", *[fmt_m(ws_cf.cell(12, c).value) for c in ext_cols]],
    ["Capital Expenditures (FF&E)", *[fmt_m(ws_cf.cell(15, c).value) for c in ext_cols]],
    ["Net GP Fund & Tech Investing", *[fmt_m(ws_cf.cell(16, c).value) for c in ext_cols]],
    ["Investing Cash Flow (CFI)", *[fmt_m(ws_cf.cell(18, c).value) for c in ext_cols]],
    ["Net Debt Issuance / (Repayment)", *[fmt_m(ws_cf.cell(20, c).value) for c in ext_cols]],
    ["TRA Cash Payments", *[fmt_m(ws_cf.cell(21, c).value) for c in ext_cols]],
    ["Class A Share Repurchases", *[fmt_m(ws_cf.cell(22, c).value) for c in ext_cols]],
    ["Class A Dividends Paid", *[fmt_m(ws_cf.cell(23, c).value) for c in ext_cols]],
    ["Financing Cash Flow (CFF)", *[fmt_m(ws_cf.cell(25, c).value) for c in ext_cols]],
    ["Ending Total Cash", *[fmt_m(ws_cf.cell(27, c).value) for c in ext_cols]],
    ["Levered Free Cash Flow (CFO-CapEx)", *[fmt_m(ws_cf.cell(29, c).value) for c in ext_cols]],
]
add_styled_table(doc, ext_hdrs, cf_ext_rows, col_widths=ext_w,
                 bold_rows={3, 6, 11, 12, 13}, highlight_rows={3, 12, 13},
                 source_note="HLNE FY24/FY26 Form 10-K, Q2 FY27 Form 10-Q, internal draft model [ASSUMPTION]. CF Ending Cash ties to BS Total Cash with 0.00 error.",
                 font_size=6.8)

# ==============================================================================
# APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
# ==============================================================================
add_h1(doc, "Appendix B: Data Sources & References", page_break=True)
add_body(doc, "All historical financial statements, share counts, debt terms, TRA disclosures, governance data, and market prices in this draft report are anchored directly to primary SEC EDGAR filings, official investor releases, and verified market feeds:")

LINKS = [
    ("SEC EDGAR — FY2026 Form 10-K (Period ended 2026-03-31, filed 2026-05-21)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000019/hlne-20260331.htm"),
    ("SEC EDGAR — Q2 FY2027 Form 10-Q (Period ended 2026-09-30, filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000056/hlne-20260930.htm"),
    ("SEC EDGAR — Q2 FY2027 Earnings Presentation & Release (Form 8-K Ex. 99.1, filed 2026-11-03)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000053/combinedexhibit991.htm"),
    ("SEC EDGAR — Q4 & Full-Year FY2026 Earnings Presentation (Form 8-K Ex. 99.1, filed 2026-05-21)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000016/combinedexhibit991.htm"),
    ("SEC EDGAR — FY2026 Definitive Proxy Statement (DEF 14A, filed 2026-07-23)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000034/hlne-20260723.htm"),
    ("SEC EDGAR — Leadership Transition Form 8-K (Item 5.02, filed 2026-10-15)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000048/hlne-20261012.htm"),
    ("SEC EDGAR — Stock Repurchase Program Form 8-K (filed 2026-02-20)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364226000009/hlne-20260220.htm"),
    ("SEC EDGAR — FY2024 Form 10-K (Historical FY2022–FY2023 Statements, filed 2024-05-23)", "https://www.sec.gov/Archives/edgar/data/1433642/000143364224000064/hlne-20240331.htm"),
    ("SEC EDGAR — XBRL Company Facts API (CIK 0001433642, fetched 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001433642.json"),
    ("Guardian Life & Hamilton Lane — Close of Long-Term Strategic Partnership (2026-01-06)", "https://www.guardianlife.com/news/release/hamilton-lane-and-guardian-close-on-long-term-strategic-partnership"),
    ("Russell Investments — Acquisition by B Capital / CalPERS Consortium (2026-07-09)", "https://russellinvestments.com/ca/about-us/newsroom/2026/russell-investments-announces-new-long-term-owners"),
    ("Hamilton Lane Investor Relations — Quarterly Reports & Webcasts", "https://shareholders.hamiltonlane.com/quarterly-reports"),
]
for lbl, url in LINKS:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.20)
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(3)
    rb = p.add_run("• "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(9); rb.font.color.rgb = NAVY_RGB
    add_hyperlink(p, lbl, url)

add_body(doc,
    "Market Data Note: Historical share prices, 52-week ranges, peer trading multiples (STEP, GCMG, RPC [formerly P10], ARES, BX, KKR, APO, TPG, CG, OWL), "
    "benchmark series (^GSPC, XLF), and US 10-Year Treasury Yield (^TNX = 4.936%) were retrieved via Yahoo Finance (yfinance) on November 30, 2026, anchored to the November 27, 2026 closing market session.",
    size=8.8
)

# ==============================================================================
# APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
# ==============================================================================
add_h1(doc, "Appendix C: Disclosures & Important Disclaimers", page_break=False)

DISC_BOX = [
    ("Draft Status Notice:",
     "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is intended solely for internal analytical review and workflow verification and must NOT be distributed externally."),
    ("Not Investment Advice:",
     "This draft report is provided strictly for informational and internal research purposes and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy. Past performance is not indicative of future results. Investing in public equities and alternative asset managers involves substantial risk, including potential loss of principal."),
    ("GAAP vs. Non-GAAP & Forward Assumptions Notice:",
     "Historical GAAP financial figures are sourced directly from Hamilton Lane Incorporated's primary SEC filings (FY2024/FY2026 Form 10-K and Q2 FY2027 Form 10-Q) and verified deterministically against SEC EDGAR XBRL data. Management Non-GAAP metrics (Fee-Related Earnings, Adjusted EBITDA, Adjusted Net Income, Non-GAAP EPS) are explicitly separated and reconciled to GAAP; our primary Unlevered DCF and SOTP valuation strictly expense Stock-Based Compensation as a real economic cost. All forward projections, valuation multiples, discount rates, and scenario ranges represent illustrative draft analyst estimates ([ASSUMPTION]) subject to independent human verification. Any unavailable or unverified data point is explicitly tagged [UNSOURCED]."),
    ("Standardized Rating Definitions:",
     "BUY: 12-month expected price return >= +15.0%. HOLD: 12-month expected price return between -10.0% and +15.0%. SELL: 12-month expected price return <= -10.0%."),
]
for hdr_d, txt_d in DISC_BOX:
    add_bullet(doc, f"**{hdr_d}** {txt_d}", marker="■ ", size=8.6, space_after=4.0)

sign_tbl = doc.add_table(rows=2, cols=3)
sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(sign_tbl)
for ci, (h, v) in enumerate([
    ("Lead Research Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]"),
    ("Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]"),
    ("Draft Date / Market Close", "2026-11-30 / Close: 2026-11-27"),
]):
    c0, c1 = sign_tbl.cell(0, ci), sign_tbl.cell(1, ci)
    set_cell_shading(c0, SUBHDR_HEX); set_cell_shading(c1, "FFFFFF")
    set_cell_margins(c0, top=45, bottom=45, left=70, right=70)
    set_cell_margins(c1, top=55, bottom=55, left=70, right=70)
    p0 = c0.paragraphs[0]; r0 = p0.add_run(h); r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.color.rgb = NAVY_RGB
    p1 = c1.paragraphs[0]; r1 = p1.add_run(v); r1.bold = True; r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.color.rgb = RED_RGB if ci < 2 else DARK_RGB

doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
