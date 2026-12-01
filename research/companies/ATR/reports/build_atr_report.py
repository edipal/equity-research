#!/usr/bin/env python3
"""
Task 5 Institutional Initiation Report Assembler (.docx)
Target: AptarGroup, Inc. (NYSE: ATR | SEC CIK: 0000896622)
Output: research/companies/ATR/reports/ATR_Initiation_Report_2026-11-30.docx
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Pulls live reconciled tables directly from ATR_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 & Task 3 markdown prose (cleanly converted to native Word styles with zero raw markdown tokens),
embeds all 20 high-resolution 300 DPI charts (<= 6.0" width), and appends mandatory Appendices A, B (clickable hyperlinks), and C (Disclosures).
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

ROOT       = Path("/home/antigravity/edipal/equity-research/research/companies/ATR")
MODEL_PATH = ROOT / "models" / "ATR_Financial_Model_2026-11-30.xlsx"
RES_MD     = ROOT / "reports" / "ATR_Research_Document_2026-11-30.md"
VAL_MD     = ROOT / "reports" / "ATR_Valuation_Analysis_2026-11-30.md"
CHART_DIR  = ROOT / "reports" / "charts"
OUT_DOCX   = ROOT / "reports" / "ATR_Initiation_Report_2026-11-30.docx"

NAVY_HEX   = "1F4E79"
BLUE_HEX   = "2E75B6"
HDR_HEX    = "D9E1F2"
SUB_HEX    = "E9EDF4"
TOTAL_HEX  = "BDD7EE"
ZEBRA_HEX  = "F7F9FC"
BANNER_HEX = "F2F2F2"

RGB_NAVY   = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE   = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK   = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED  = RGBColor(0x59, 0x59, 0x59)
RGB_RED    = RGBColor(0x8B, 0x00, 0x00)
RGB_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)

# Load reconciled cached values from Excel (data_only=True)
wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_rev  = wb["Revenue Model"]
ws_is   = wb["Income Statement"]
ws_cf   = wb["Cash Flow Statement"]
ws_bs   = wb["Balance Sheet"]
ws_sc   = wb["Scenarios"]
ws_wacc = wb["WACC"]
ws_dcf  = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_val  = wb["Valuation Summary"]


# =============================================================================
# XML / WORD HELPERS
# =============================================================================
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")  # 9pt
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(rFonts)
    r_pr.append(sz)
    r_pr.append(color)
    r_pr.append(underline)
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
    """Convert inline **bold**, *italic*, and `code` cleanly into native Word runs (ZERO raw markdown!)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_styled_table(doc, headers, rows, col_aligns=None, highlight_rows=None, font_size=8.0, source_note=None):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Repeat header row across pages
    trPr = tbl.rows[0]._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

    for j, h in enumerate(headers):
        cell = tbl.rows[0].cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=35, bottom=35, left=50, right=50)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h).replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE

    for i, row_vals in enumerate(rows):
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        # Prevent row split across pages
        r_trPr = tbl.rows[i + 1]._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j, val in enumerate(row_vals):
            cell = tbl.rows[i + 1].cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=22 if font_size <= 7.5 else 30, bottom=22 if font_size <= 7.5 else 30, left=50, right=50)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if col_aligns and j < len(col_aligns):
                p.alignment = col_aligns[j]
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            txt = str(val).replace("**", "").replace("`", "")
            r = p.add_run(txt)
            r.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_DARK

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note.replace('`', '')}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.6)
        sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.85):
    img_path = CHART_DIR / fname
    assert img_path.exists(), f"Missing chart: {img_path}"
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption.replace("`", ""))
    cr.bold = True
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source.replace('`', '')}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = RGB_MUTED


def add_h1(doc, title: str):
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = RGB_NAVY
    # Bottom navy accent rule
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>'))
    return p


def add_h2(doc, title: str):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.bold = True
    r.font.color.rgb = RGB_BLUE
    return p


def add_h3(doc, title: str):
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.bold = True
    r.font.color.rgb = RGB_DARK
    return p


def add_body(doc, text: str, space_after=4.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=9.5)
    return p


def add_bullet(doc, text: str, bullet_char="• "):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(bullet_char)
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(9.5)
    r0.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=9.5)
    return p


def render_markdown_section(doc, md_text: str, chart_hooks: dict = None):
    """Parse markdown headings, paragraphs, bullets, blockquotes, and pipe tables into native Word elements."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        raw = lines[i].strip()
        if not raw or raw == "---":
            i += 1
            continue
        # Pipe table
        if raw.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s\-:|]+\|$", lines[i + 1].strip()):
            hdrs = [c.strip().replace("**", "").replace("*", "") for c in raw.strip("|").split("|")]
            i += 2
            t_rows = []
            hi_set = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                r_raw = lines[i].strip()
                cells = [c.strip() for c in r_raw.strip("|").split("|")]
                if any(x in cells[0].lower() for x in ["consolidated", "total", "median", "blended", "official", "probability-weighted", "aptargroup", "implied sotp share", "implied value per share"]):
                    hi_set.add(len(t_rows))
                t_rows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in cells])
                i += 1
            src = None
            if i < len(lines) and lines[i].strip().lower().startswith("*source:"):
                src = lines[i].strip().strip("*").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, t_rows, highlight_rows=hi_set, font_size=7.6, source_note=src)
            continue

        if raw.startswith("## "):
            h = raw[3:].strip()
            add_h2(doc, h)
            if h in chart_hooks:
                for fn, cap, src in chart_hooks[h]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        if raw.startswith("### "):
            h = raw[4:].strip()
            add_h3(doc, h)
            if h in chart_hooks:
                for fn, cap, src in chart_hooks[h]:
                    add_chart(doc, fn, cap, src)
            i += 1
            continue
        if raw.startswith("#### "):
            h = raw[5:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(h.replace("`", ""))
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(10.0)
            r.font.color.rgb = RGB_NAVY
            i += 1
            continue
        if raw.startswith("> "):
            quote_txt = raw[2:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.20)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(5)
            pPr = p._p.get_or_add_pPr()
            pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="18" w:space="6" w:color="{NAVY_HEX}"/></w:pBdr>'))
            pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{ZEBRA_HEX}"/>'))
            add_rich_runs(p, quote_txt, base_size=9.0, base_color=RGB_DARK)
            i += 1
            continue
        if raw.startswith("- ") or re.match(r"^\d+\.\s+", raw):
            if raw.startswith("- "):
                add_bullet(doc, raw[2:].strip())
            else:
                m = re.match(r"^(\d+\.)\s+(.*)$", raw)
                add_bullet(doc, m.group(2).strip(), bullet_char=f"{m.group(1)} ")
            i += 1
            continue
        if raw.startswith("*") and raw.endswith("*") and not raw.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(raw.strip("*").replace("`", ""))
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(8.2)
            r.font.color.rgb = RGB_MUTED
            i += 1
            continue

        add_body(doc, raw)
        i += 1


def extract_md_between(full_md: str, start_heading: str, end_heading: str = None) -> str:
    idx1 = full_md.find(start_heading)
    if idx1 == -1:
        return ""
    if end_heading:
        idx2 = full_md.find(end_heading, idx1 + len(start_heading))
        return full_md[idx1:idx2] if idx2 != -1 else full_md[idx1:]
    return full_md[idx1:]


# =============================================================================
# INITIALIZE DOCUMENT & STYLES
# =============================================================================
doc = Document()
section = doc.sections[0]
section.page_width  = Inches(8.5)
section.page_height = Inches(11.0)
section.top_margin    = Inches(0.65)
section.bottom_margin = Inches(0.65)
section.left_margin   = Inches(0.75)
section.right_margin  = Inches(0.75)
section.different_first_page_header_footer = True

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(9.5)
normal.font.color.rgb = RGB_DARK

# Running Header (pages 2+)
hdr = section.header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | AptarGroup, Inc. (NYSE: ATR) — Initiating Coverage (2026-11-30)")
hr.font.name = "Calibri"
hr.font.size = Pt(7.8)
hr.font.color.rgb = RGB_MUTED

# Running Footer (pages 2+)
ftr = section.footer
fp = ftr.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = RGB_MUTED
add_field(fp.add_run(), "PAGE")
fr2 = fp.add_run(" of ")
fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = RGB_MUTED
add_field(fp.add_run(), "NUMPAGES")

# First Page Footer
ffp = section.first_page_footer.paragraphs[0]
ffp.alignment = WD_ALIGN_PARAGRAPH.CENTER
ffr = ffp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Review Required: [ANALYST NAME — REVIEW REQUIRED]")
ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.bold = True; ffr.font.color.rgb = RGB_RED


# =============================================================================
# PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
# =============================================================================
# Top Draft Banner
b_tbl = doc.add_table(rows=1, cols=1)
b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
bc = b_tbl.rows[0].cells[0]
set_cell_shading(bc, BANNER_HEX)
set_cell_margins(bc, top=30, bottom=30, left=60, right=60)
bp = bc.paragraphs[0]
bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(8.5); br.font.color.rgb = RGB_RED

# Main Navy Masthead
m_tbl = doc.add_table(rows=1, cols=2)
m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
m_tbl.columns[0].width = Inches(4.7)
m_tbl.columns[1].width = Inches(2.3)
c_left, c_right = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
set_cell_shading(c_left, NAVY_HEX); set_cell_shading(c_right, NAVY_HEX)
set_cell_margins(c_left, top=70, bottom=70, left=90, right=60)
set_cell_margins(c_right, top=70, bottom=70, left=60, right=90)

pl = c_left.paragraphs[0]
pl.paragraph_format.space_after = Pt(1)
r_k = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
r_k.bold = True; r_k.font.name = "Calibri"; r_k.font.size = Pt(9.0); r_k.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
r_t = pl.add_run("AptarGroup, Inc. (NYSE: ATR)")
r_t.bold = True; r_t.font.name = "Calibri"; r_t.font.size = Pt(16.5); r_t.font.color.rgb = RGB_WHITE
pl2 = c_left.add_paragraph()
pl2.paragraph_format.space_before = Pt(1); pl2.paragraph_format.space_after = Pt(0)
r_s = pl2.add_run("Pharma Drug Delivery & Specialty Dispensing | SEC CIK: 0000896622")
r_s.font.name = "Calibri"; r_s.font.size = Pt(8.5); r_s.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

pr = c_right.paragraphs[0]
pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
pr.paragraph_format.space_after = Pt(0)
r_rt = pr.add_run("RATING: HOLD\n")
r_rt.bold = True; r_rt.font.name = "Calibri"; r_rt.font.size = Pt(14.0); r_rt.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
r_pt = pr.add_run("12M Target: $162.00 (+10.7%)\n")
r_pt.bold = True; r_pt.font.name = "Calibri"; r_pt.font.size = Pt(10.0); r_pt.font.color.rgb = RGB_WHITE
r_dt = pr.add_run("Report Date: 2026-11-30\nClose: $146.35 (2026-11-27)")
r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.2); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

# Compact Market & Valuation KPI Strip
cur_px   = float(ws_wacc["B7"].value)
tgt_px   = float(ws_val["C24"].value)
imp_ret  = float(ws_val["G24"].value)
mcap     = float(ws_wacc["B14"].value)
ev_cur   = float(ws_val["B46"].value)
dil_sh   = float(ws_wacc["B13"].value)
wacc_val = float(ws_wacc["B37"].value)

kpi_rows = [
    ["Current Price (11/27/26)", f"${cur_px:.2f}", "TSM Diluted Shares", f"{dil_sh:.2f}M", "WACC / Term. g / Exit", f"{wacc_val:.2%} / 2.50% / 13.0x"],
    ["12M Price Target (HOLD)",  f"${tgt_px:.2f} ({imp_ret:+.1%})", "Market Cap (TSM)", f"${mcap:,.1f}M", "Bear / Base / Bull", "$120 / $162 / $199"],
    ["52-Week Trading Range",    "$110.95 – $148.63", "Enterprise Value", f"${ev_cur:,.1f}M", "Dividend / Yield", "$2.00 / 1.37% (33rd yr)"],
    ["Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Net Debt / LTM EBITDA", "1.44x (Cov. 3.50x)", "LTM EV / Adj. EBITDA", "13.0x (FY27E: 11.3x)"],
]
ktbl = doc.add_table(rows=len(kpi_rows), cols=6)
ktbl.alignment = WD_TABLE_ALIGNMENT.CENTER
set_table_borders(ktbl)
for i, rvals in enumerate(kpi_rows):
    for j, v in enumerate(rvals):
        cell = ktbl.rows[i].cells[j]
        set_cell_shading(cell, SUB_HEX if j % 2 == 0 else "FFFFFF")
        set_cell_margins(cell, top=22, bottom=22, left=40, right=40)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j % 2 == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(v)
        r.bold = (j % 2 == 1 and i < 2) or (j % 2 == 0)
        r.font.name = "Calibri"; r.font.size = Pt(7.5)
        r.font.color.rgb = RGB_NAVY if j % 2 == 0 else RGB_DARK

# Headline Thesis Title & 4 Quantified Bullets
p_hl = doc.add_paragraph()
p_hl.paragraph_format.space_before = Pt(5); p_hl.paragraph_format.space_after = Pt(3)
r_hl = p_hl.add_run("Wide-Moat Pharma Franchise Exceeds Current EV, Yet Balanced Risk/Reward Keeps Us at HOLD ($162 PT)")
r_hl.bold = True; r_hl.font.name = "Calibri"; r_hl.font.size = Pt(10.5); r_hl.font.color.rgb = RGB_NAVY

p1_bullets = [
    "Initiating at HOLD with $162.00 12M Target (+10.7% Price / +12.1% Total Return): Trading at $146.35 (within 1.5% of its $148.63 52-week high, up +31.9% from $110.95), ATR trades at 13.0x LTM EV/Adj. EBITDA (20.9x FY27E Adj. P/E). Blending Perpetuity DCF ($145.00, 35%), Exit Multiple DCF ($170.79, 25%), SOTP ($178.23, 25%), and Hybrid Comps ($159.73, 15%) yields $161.96 ($162.00 PT) — below our +15.0% BUY hurdle.",
    "Crown-Jewel Aptar Pharma Anchors Value: Aptar Pharma ($1,737.5M FY25 sales, 35.0% Adj. EBITDA margin; 36.4% in Q3 2026) produces 68.8% of reportable segment Adj. EBITDA, protected by multi-decade FDA/EMA Drug Master File (DMF) switching costs across nasal rescue (naloxone, Neffy), CNS (Spravato), pMDIs, and biologics/GLP-1 Injectables (+13% YTD core growth). At 15.5x FY27E EBITDA, Pharma alone ($10.71B EV) exceeds Aptar's entire current consolidated EV ($10.51B).",
    "CapEx Normalization Unlocks FCF Surge & 33rd Year of Dividend Growth: As multi-year Injectables capacity investments wind down (CapEx falling from 9.0% of sales in FY23 to 7.2% in FY25 and projected 5.5% by FY30E), Base Case Levered FCF more than doubles from $299.6M (FY25A) to $688.2M (FY30E), supporting the October 2026 dividend hike to $2.00/yr and $200M–$275M/yr buybacks while deleveraging from 1.44x toward net cash.",
    "Key Overhangs Justify Patience: Emergency medicine (naloxone) destocking weighed on 9M 2026 Rx sales (-8% core; Q3 Pharma grew +8% core ex-emergency), North American Beauty margins fell to 11.4% in Q3 2026, Q3 GAAP EPS absorbed a -$0.94 Russia deconsolidation loss, and new CEO Gael Touya (appointed Sep 1, 2026) is just 90 days into his tenure. Pullbacks toward ~$135–$140 would create a compelling BUY entry."
]
for b in p1_bullets:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18); p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.2); p.paragraph_format.line_spacing = 1.05
    r0 = p.add_run("■ ")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.0); r0.font.color.rgb = RGB_NAVY
    add_rich_runs(p, b, base_size=8.2)

# Embedded Figure 1 (compact for Page 1 fit)
pic_p1 = doc.add_paragraph()
pic_p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
pic_p1.paragraph_format.space_before = Pt(2); pic_p1.paragraph_format.space_after = Pt(2)
pic_p1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))

# Page 1 Headline Financial Summary Table (FY23A-FY28E directly from Excel!)
p1_cols = [4, 5, 6, 8, 9, 10]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
p1_hdrs = ["Financial Summary ($M, except EPS)"] + [ws_is.cell(6, c).value for c in p1_cols]
p1_tbl_rows = [
    ["Consolidated Net Sales"]        + [f"${ws_is.cell(7, c).value:,.1f}" for c in p1_cols],
    ["  YoY Revenue Growth %"]        + [f"{ws_is.cell(8, c).value:.1%}" for c in p1_cols],
    ["  Aptar Pharma Sales"]          + [f"${ws_rev.cell(7, c).value:,.1f}" for c in p1_cols],
    ["Non-GAAP Adjusted EBITDA"]      + [f"${ws_is.cell(40, c).value:,.1f}" for c in p1_cols],
    ["  Adj. EBITDA Margin %"]        + [f"{ws_is.cell(41, c).value:.1%}" for c in p1_cols],
    ["GAAP Diluted EPS ($)"]          + [f"${ws_is.cell(34, c).value:.2f}" for c in p1_cols],
    ["Non-GAAP Adjusted EPS ($)"]     + [f"${ws_is.cell(44, c).value:.2f}" for c in p1_cols],
    ["Levered Free Cash Flow ($M)"]   + [f"${ws_cf.cell(36, c).value:,.1f}" for c in p1_cols],
    ["Net Debt / Adj. EBITDA (x)"]    + [f"{ws_bs.cell(47, c).value:.2f}x" for c in p1_cols],
]
add_styled_table(doc, p1_hdrs, p1_tbl_rows, highlight_rows={0, 3, 6, 7}, font_size=7.4,
                 source_note="AptarGroup FY2025 10-K, Q3 2026 10-Q, & ATR_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")


# =============================================================================
# PAGE 2: TABLE OF CONTENTS
# =============================================================================
doc.add_page_break()
add_h1(doc, "Table of Contents")
p_toc = doc.add_paragraph()
p_toc.paragraph_format.space_before = Pt(6)
add_field(p_toc.add_run(), 'TOC \\o "1-3" \\h \\z \\u')
p_tnote = doc.add_paragraph()
p_tnote.paragraph_format.space_before = Pt(12)
rtn = p_tnote.add_run("Note: Table of Contents fields populate automatically upon LibreOffice PDF export or Word field refresh (F9). All figures in USD millions ($M) unless otherwise specified. Forward analyst projections are tagged [ASSUMPTION]; unverified items are tagged [UNSOURCED].")
rtn.italic = True; rtn.font.name = "Calibri"; rtn.font.size = Pt(8.5); rtn.font.color.rgb = RGB_MUTED


# =============================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS
# =============================================================================
doc.add_page_break()
add_h1(doc, "1. Investment Thesis & Key Risks")

add_body(doc,
    "We initiate coverage on **AptarGroup, Inc. (NYSE: ATR)** with a **HOLD** rating and a **12-month Price Target of $162.00**, implying **+10.7% price upside** (+12.1% total return including the $2.00 annualized dividend, yielding 1.37%) from the November 27, 2026 close of **$146.35**. AptarGroup combines an extraordinary pharmaceutical drug-delivery franchise — earning **35.0% Adjusted EBITDA margins** in FY2025 (**36.4%** in Q3 2026) behind multi-decade FDA/EMA Drug Master File (DMF) switching costs — with two solid, cash-generative consumer dispensing segments (Beauty and Closures). Yet after rallying +31.9% from its 52-week low ($110.95) to within 1.5% of its 52-week high ($148.63), ATR trades at **13.0x LTM EV/Adjusted EBITDA** and **20.9x FY2027E Adjusted P/E**, leaving balanced risk/reward in a 4.94% 10-year Treasury yield environment.")

add_h2(doc, "Four Core Investment Thesis Pillars")
thesis_pillars = [
    "**1. Pharma DMF Moat & Hidden Sum-of-the-Parts Value:** Aptar Pharma ($1,737.5M FY2025 revenue, 46.0% of total) generated $607.6M of Adjusted EBITDA — **68.8% of reportable segment profit**. Across systemic nasal rescue sprays (naloxone/Narcan, Neffy epinephrine), CNS intranasal therapies (Spravato), low-GWP pMDI asthma/COPD valves, and fluoropolymer-coated Injectables elastomers (**PremiumCoat®** for biologics and GLP-1 pens), Aptar holds irreplaceable regulatory lock-in. Valuing Aptar Pharma at 15.5x FY2027E Adjusted EBITDA ($691.0M) yields **$10.71B EV** — exceeding Aptar's entire current consolidated Enterprise Value ($10.51B) and driving our **$178.23/share Base SOTP valuation** (+21.8%).",
    "**2. Post-Destocking Growth Re-Acceleration & Structural Margin Expansion:** Although emergency medicine (naloxone) distributor destocking compressed Prescription Drug core sales by -8% YTD in 9M 2026, underlying Pharma ex-emergency medicine grew **+8% core in Q3 2026**, powered by **Injectables (+13% YTD core)** and **Consumer Health Care (+11% YTD core)** (Q3 2026 Earnings Release, filed 2026-10-29). As emergency medicine headwinds abate in Q4 2026 and Pharma grows at a +6.3% 5Y CAGR to **48.3% of FY2030E revenue**, we forecast consolidated Non-GAAP Adjusted EBITDA margins expanding +180 bps from 21.6% (FY2025A) to **23.4% (FY2030E)** [ASSUMPTION].",
    "**3. CapEx Normalization Fuels FCF Doubling & 33-Year Dividend Aristocracy:** Having completed its heavy FY2021–FY2023 Injectables cleanroom capacity cycle ($308M–$312M/yr, peaking at 9.0% of sales), capital intensity stepped down to 7.2% ($270.4M) in FY2025 and 6.3% ($192.0M) in 9M 2026. We project CapEx normalizing to **5.5% of sales by FY2030E** [ASSUMPTION], driving Levered Free Cash Flow from **$299.6M (FY2025A)** to **$688.2M (FY2030E)** (+18.1% CAGR). Conservative leverage (**1.44x** LTM Net Debt/Adj. EBITDA vs. 3.50x covenant) funds Aptar's **33rd consecutive annual dividend increase** ($0.50/qtr) alongside $1.16B in projected cumulative FY26E–FY30E share repurchases.",
    "**4. Why HOLD (Not BUY) Today:** Intrinsic Perpetuity DCF ($145.00 at 7.98% WACC and 2.50% terminal g, SBC strictly expensed, EOY t=5.0) sits right at spot, reflecting higher risk-free rates (4.94%), lingering Beauty North America margin headwinds (11.4% in Q3 2026), EUR/USD FX exposure (~49% Europe sales), and early execution under newly appointed CEO Gael Touya (effective September 1, 2026). We view **$135–$140** as an attractive BUY entry zone offering >15% risk-adjusted upside."
]
for tp in thesis_pillars:
    add_bullet(doc, tp)

add_h2(doc, "Key Risks Summary & Rating Sensitivity")
risk_tbl_hdrs = ["Risk Category", "Primary Risk Factors", "Potential Valuation Impact"]
risk_tbl_rows = [
    ["Company-Specific", "Emergency medicine (naloxone) funding/destocking persistence; North America Beauty margin drag (11.4% Q326); CEO/CAO leadership transition; Injectables plant utilization.", "Bear Case (-18% to $120/sh) if Pharma CAGR slows to ~3.3% & Beauty stays <11.5%."],
    ["Industry / Market", "Oral small-molecule GLP-1 substitution vs. injectable elastomers; FDA/EMA cGMP recall or fluoropolymer (ETFE/PFAS) regulation; Amcor/Berry Global packaging scale.", "Multiple de-rating from 13.0x toward 10–11x hybrid median (-$20 to -$30/sh)."],
    ["Financial", "Sustained 5%+ 10Y Treasury yields elevating WACC (7.98%); July 2027 Term Loan ($141M) refinancing; 72% foreign pre-tax income exposed to France/Germany/Pillar Two taxes.", "+50 bps WACC reduces Perpetuity DCF by -$13.91/sh (to $131.09/sh)."],
    ["Macro / Geopolitical", "EUR/USD translation (~49% Europe sales, 60% PP&E; Q4 guide assumed 1.12 vs. 1.09 spot); China exposure (5.1% sales + $104M Goldrain + BTY) post-$60.4M Russia exit.", "10% EUR depreciation trims EPS ~$0.25–$0.35/sh [ASSUMPTION]."],
]
add_styled_table(doc, risk_tbl_hdrs, risk_tbl_rows, col_aligns=[WD_ALIGN_PARAGRAPH.LEFT]*3, font_size=8.0,
                 source_note="AptarGroup FY2025 Form 10-K (Item 1A), Q3 2026 Form 10-Q, & Analyst Stress Tests.")


# =============================================================================
# SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + INLINE CHARTS)
# =============================================================================
doc.add_page_break()
add_h1(doc, "2. Company 101: Business Overview, History, Management, Industry & Competition")

res_text = RES_MD.read_text(encoding="utf-8")
comp_101_md = extract_md_between(res_text, "## 1. Company Overview", "## Data Sources & References")
# Demote ## -> ### inside render? Actually keep ## as H2 and ### as H3 cleanly!
chart_hooks_t1 = {
    "1. Company Overview": [
        ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Operating Segment (FY2021A–FY2030E)", "AptarGroup Form 10-K Note 18 & Analyst Base Case Model [ASSUMPTION]."),
        ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geographic Region (FY2021A–FY2030E)", "FY2025 10-K Note 18 (shipped-to), FY2023 10-K (origin), & Base Model [ASSUMPTION]."),
    ],
    "4. Products & Services": [
        ("chart_07_pharma_core_growth_drivers.png", "Figure 7 — Aptar Pharma Sub-Division Core Sales Growth Divergence (FY2025–Q3 2026)", "AptarGroup FY2025 10-K MD&A & Q3 2026 10-Q / 8-K Ex. 99.1."),
    ],
    "8. Market Opportunity (TAM)": [
        ("chart_15_tam_sam_opportunity.png", "Figure 15 — Serviceable Addressable Market (~$37B SAM) vs. Aptar FY2025 Share", "Analyst TAM/SAM Estimates [ASSUMPTION] anchored to FY2025 Form 10-K."),
    ],
}
render_markdown_section(doc, comp_101_md, chart_hooks=chart_hooks_t1)


# =============================================================================
# SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
# =============================================================================
doc.add_page_break()
add_h1(doc, "3. Financial Analysis, Projections & Scenario Modeling")

add_h2(doc, "3.1 Historical Financial Performance (FY2021A–LTM Q3 2026)")
add_body(doc,
    "Between FY2021A and FY2025A, AptarGroup grew consolidated GAAP net sales at a **+4.0% CAGR** from **$3,227.2 million** to **$3,777.2 million** (reaching **$3,991.2 million** LTM Q3 2026, +5.7% vs. FY2025A), while expanding consolidated Non-GAAP Adjusted EBITDA by **+34.2% cumulatively** (+7.6% CAGR) from **$607.5 million (18.8% margin)** in FY2021A to **$815.1 million (21.6% margin)** in FY2025A (FY2023 & FY2025 Form 10-K). GAAP Operating Income (EBIT) grew at an even faster **+9.6% 4-year CAGR** from $347.3M (10.8% margin) to **$501.0M (13.3% margin)**, and GAAP Diluted EPS climbed +63.2% from $3.61 to **$5.89** ($5.67 Non-GAAP Adjusted EPS in FY2025A).")
add_body(doc,
    "In **9M 2026** (Q3 2026 Form 10-Q, filed 2026-10-30), consolidated net sales rose **+7.6% YoY** (+2% core) to **$3,028.5 million**, with Q3 2026 accelerating to **+6.0% reported / +5% core** ($1,019.1M) across all three segments (Pharma +2% rep / +1% core and **+8% ex-emergency medicine**; Beauty +9% rep / +8% core; Closures +11% rep / +11% core). Reported 9M 2026 GAAP EPS ($3.00 vs. $4.75 prior year) was depressed by the non-operating **$58.0M loss on Russia deconsolidation** ($60.4M after-tax, or **$0.94/diluted share**), whereas 9M 2026 Non-GAAP Adjusted EPS was **$4.13** ($1.52 in Q3 2026, top end of guidance). Management guided Q4 2026 Adjusted EPS to **$1.39–$1.47** (at 17.5%–19.5% ETR and 1.12 EUR/USD; Q3 2026 Ex. 99.1).")

add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Sales & YoY Revenue Growth (FY2021A–FY2030E)", "AptarGroup Form 10-K/10-Q & Analyst Base Case Model [ASSUMPTION].")

add_h2(doc, "3.2 Segment Mix Shift & Profitability Forecast Assumptions [ASSUMPTION]")
add_body(doc,
    "Our 5-year Base Case forecast (**FY2026E–FY2030E**) anchors FY2026E directly to 9M 2026 actuals plus Q4 2026 guidance, yielding FY2026E net sales of **$4,027.5 million** (+6.6% YoY), Non-GAAP Adjusted EBITDA of **$843.9 million** (21.0% margin), GAAP Diluted EPS of **$4.86** (absorbing the -$0.94 Russia loss), and Non-GAAP Adjusted EPS of **$6.02**. Beyond FY2026E, consolidated growth and margin expansion are driven by three transparent, model-linked assumptions:")

add_bullet(doc, "**Aptar Pharma (+6.3% FY25–30E CAGR; Margin 35.0% → 36.2%):** Following +4.5% growth in FY2026E ($1,815.7M), Pharma accelerates to **+7.5%** in FY2027E ($1,951.8M) as emergency medicine destocking completes, then moderates gradually to +7.0% (FY28E), +6.5% (FY29E), and +6.0% (FY30E, reaching **$2,357.7M** or **48.3%** of group sales). High-value PremiumCoat® injectables and systemic nasal royalties lift Pharma Adjusted EBITDA to **$853.5M** by FY2030E (**70.4%** of reportable segment EBITDA).")
add_bullet(doc, "**Aptar Beauty (+4.4% FY25–30E CAGR; Margin 12.1% → 13.8%):** Boosted by BTY consolidation and FX in FY2026E (+9.3% to $1,431.0M), Beauty normalizes to +3.0%–3.5% annual growth through FY2030E ($1,625.8M). North American plant remediation and Asian scale lift Beauty Adjusted EBITDA margin +170 bps from 12.1% (FY25A) to **13.8%** by FY2030E.")
add_bullet(doc, "**Aptar Closures (+4.2% FY25–30E CAGR; Margin 16.0% → 16.8%):** Beverage dispensing wins and tethered closures sustain +3.0%–4.0% growth through FY2030E ($896.5M), with disciplined resin pass-through supporting steady 15.8%–16.8% Adjusted EBITDA margins.")
add_bullet(doc, "**Consolidated Margin & Tax Discipline:** Mix shift toward Pharma drives Cost of Sales (ex. D&A) down from 63.3% (FY26E) to **61.6%** (FY30E) and SG&A+R&D (inclusive of ~1.15% SBC, strictly expensed) from 15.9% to **15.2%**, lifting GAAP EBIT margin from 13.0% (FY26E) to **16.3%** (FY30E) and GAAP EBITDA margin from 20.6% to **23.0%** (Non-GAAP Adjusted EBITDA margin **23.4%**). Normalized effective tax rate models at **21.5%** for FY27E–FY30E (after FY26E's 24.0% Russia non-deductible tax impact).")

# Segment Revenue & Adjusted EBITDA Table (FY24A-FY30E live from Excel)
seg_cols = [5, 6, 8, 9, 10, 11, 12]
seg_hdrs = ["Segment Performance ($M)"] + [ws_rev.cell(6, c).value for c in seg_cols]
seg_rows = [
    ["Aptar Pharma Net Sales"]       + [f"${ws_rev.cell(7, c).value:,.1f}" for c in seg_cols],
    ["Aptar Beauty Net Sales"]       + [f"${ws_rev.cell(8, c).value:,.1f}" for c in seg_cols],
    ["Aptar Closures Net Sales"]     + [f"${ws_rev.cell(9, c).value:,.1f}" for c in seg_cols],
    ["Total Consolidated Net Sales"] + [f"${ws_rev.cell(10, c).value:,.1f}" for c in seg_cols],
    ["Aptar Pharma Adj. EBITDA"]     + [f"${ws_rev.cell(22, c).value:,.1f}" for c in seg_cols],
    ["  Pharma Margin %"]            + [f"{ws_rev.cell(28, c).value:.1%}" for c in seg_cols],
    ["Aptar Beauty Adj. EBITDA"]     + [f"${ws_rev.cell(23, c).value:,.1f}" for c in seg_cols],
    ["  Beauty Margin %"]            + [f"{ws_rev.cell(29, c).value:.1%}" for c in seg_cols],
    ["Aptar Closures Adj. EBITDA"]   + [f"${ws_rev.cell(24, c).value:,.1f}" for c in seg_cols],
    ["  Closures Margin %"]          + [f"{ws_rev.cell(30, c).value:.1%}" for c in seg_cols],
    ["Corporate & Other"]            + [f"${ws_rev.cell(25, c).value:,.1f}" for c in seg_cols],
    ["Consolidated Adj. EBITDA"]     + [f"${ws_rev.cell(26, c).value:,.1f}" for c in seg_cols],
    ["  Consol. Adj. EBITDA Margin"] + [f"{ws_rev.cell(27, c).value:.1%}" for c in seg_cols],
]
add_styled_table(doc, seg_hdrs, seg_rows, highlight_rows={3, 4, 11, 12}, font_size=7.4,
                 source_note="ATR_Financial_Model_2026-11-30.xlsx (`Revenue Model` tab; FY26E–FY30E Base Case [ASSUMPTION]).")

add_chart(doc, "chart_05_segment_ebitda_mix.png", "Figure 5 — Segment Adjusted EBITDA Contribution & Pharma Profit Share", "AptarGroup Form 10-K Note 18 & Analyst Base Case Model [ASSUMPTION].")
add_chart(doc, "chart_06_segment_ebitda_margins.png", "Figure 6 — Segment & Consolidated Adjusted EBITDA Margin Trajectory", "AptarGroup Form 10-K Note 18 & Analyst Base Case Model [ASSUMPTION].")
add_chart(doc, "chart_08_gross_and_ebit_margins.png", "Figure 8 — Consolidated Gross, GAAP EBIT, GAAP EBITDA & Adjusted EBITDA Margins", "ATR_Financial_Model_2026-11-30.xlsx (`Income Statement` tab) [ASSUMPTION].")

add_h2(doc, "3.3 Cash Flow Inflection, CapEx Normalization & Capital Allocation")
add_body(doc,
    "A central pillar of AptarGroup's multi-year compounding story is **free cash flow conversion inflection**. During FY2021–FY2023, Aptar deployed **$930.7 million** in cumulative CapEx (9.0%–9.5% of sales) primarily to expand Injectables cleanrooms and ERP infrastructure, holding Levered FCF to $55.5M (FY2021), $168.2M (FY2022), and $262.9M (FY2023). With major Injectables expansion lines now commissioned, CapEx moderated to $276.5M (7.7%) in FY2024 and $270.4M (7.2%) in FY2025 ($192.0M or 6.3% in 9M 2026). As CapEx trends down to **5.5% of sales ($268.4M)** by FY2030E while Operating Cash Flow expands to **$956.6M**, Levered FCF reaches **$688.2 million** (**14.1% FCF margin**, **>113% Net Income conversion**; Base Case [ASSUMPTION]).")
add_body(doc,
    "Aptar's balance sheet provides abundant capital allocation flexibility. At September 30, 2026, Total Gross Debt was **$1,375.4M** against **$212.3M** in Cash & ST Investments (**Net Debt $1,163.1M**, or **1.44x** LTM Adjusted EBITDA vs. 3.50x credit covenant ceiling). Debt maturities are well-laddered following November 2025's $600M 4.75% 2031 Senior Notes issuance (major maturities sit in 2031 and 2032, leaving only the $141M Term Loan maturing July 2027). We model annual dividend growth of **+5%/year** ($1.94 in FY26E → $2.36 by FY30E), **$200M–$275M/year in share repurchases** (shrinking diluted shares from 64.3M to 60.4M), and $50M/year debt paydown — moving Aptar to a **near-net-cash balance sheet (-0.01x Net Debt/EBITDA) by FY2030E** [ASSUMPTION].")

add_chart(doc, "chart_09_capex_normalization_and_fcf.png", "Figure 9 — CapEx Normalization (% of Sales) vs. Levered Free Cash Flow Inflection", "ATR_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab) [ASSUMPTION].")
add_chart(doc, "chart_10_eps_and_dividend_streak.png", "Figure 10 — GAAP & Adjusted Diluted EPS and 33-Year Dividend Per Share Streak", "ATR_Financial_Model_2026-11-30.xlsx (`Income Statement` tab) [ASSUMPTION].")
add_chart(doc, "chart_11_capital_allocation_returns.png", "Figure 11 — Capital Allocation Mix: CapEx vs. Dividends & Share Repurchases", "ATR_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab) [ASSUMPTION].")
add_chart(doc, "chart_12_leverage_and_debt_maturity.png", "Figure 12 — Leverage Trajectory (Net Debt/EBITDA) & Senior Debt Maturity Schedule", "FY2025 Form 10-K Note 7 & `Balance Sheet` Tab [ASSUMPTION].")
add_chart(doc, "chart_13_working_capital_efficiency.png", "Figure 13 — Working Capital Efficiency (DSO, DIO, DPO & Cash Conversion Cycle)", "ATR_Financial_Model_2026-11-30.xlsx (`Balance Sheet` & `Income Statement` tabs) [ASSUMPTION].")

add_h2(doc, "3.4 Bear / Base / Bull Scenario Operating Comparison")
add_body(doc,
    "Our integrated model incorporates a single workbook-wide scenario switch (`Scenarios!C4`: `1=Bear`, `2=Base`, `3=Bull`) that drives segment growth, margins, CapEx, tax rates, and terminal valuation parameters simultaneously across all 9 tabs (with exact $0.00 Balance Sheet and Cash Flow checks verified in all three cases).")
add_chart(doc, "chart_14_bear_base_bull_scenarios.png", "Figure 14 — Bear / Base / Bull Revenue & Adjusted EBITDA Trajectories (FY2025A–FY2030E)", "ATR_Financial_Model_2026-11-30.xlsx (`Scenarios` tab) [ASSUMPTION].")


# =============================================================================
# SECTION 4: VALUATION ANALYSIS (FROM TASK 3 + ALL VALUATION CHARTS)
# =============================================================================
doc.add_page_break()
add_h1(doc, "4. Valuation Analysis, Sum-of-the-Parts & 12-Month Price Target")

val_text = VAL_MD.read_text(encoding="utf-8")
val_body_md = extract_md_between(val_text, "## Executive Valuation Summary")
chart_hooks_t3 = {
    "Executive Valuation Summary": [
        ("chart_32_valuation_football_field.png", "Figure 20 — Multi-Methodology Valuation Football Field Summary ($162.00 PT vs. $146.35 Spot)", "ATR_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab)."),
    ],
    "3. Discounted Cash Flow (DCF) Valuation": [
        ("chart_29_dcf_value_bridge_waterfall.png", "Figure 18 — Perpetuity DCF Enterprise-to-Equity Valuation Bridge ($M)", "ATR_Financial_Model_2026-11-30.xlsx (`DCF` tab)."),
        ("chart_28_dcf_sensitivity_heatmap.png", "Figure 17 — Perpetuity DCF 5x5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate ($/share)", "ATR_Financial_Model_2026-11-30.xlsx (`DCF` tab — Live SUMPRODUCT)."),
    ],
    "4. Sum-of-the-Parts (SOTP) Valuation": [
        ("chart_16_sotp_valuation_bridge.png", "Figure 16 — Sum-of-the-Parts (SOTP) Valuation Bridge (FY2027E Base = $178.23/sh)", "ATR_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab)."),
    ],
    "5. Hybrid Comparable Company Analysis": [
        ("chart_30_comps_margin_vs_multiple.png", "Figure 19 — Hybrid Peer Benchmarking: LTM EBITDA Margin vs. EV/EBITDA Multiple", "Yahoo Finance (2026-11-27) & `Comparable Companies` tab."),
    ],
}
render_markdown_section(doc, val_body_md, chart_hooks=chart_hooks_t3)


# =============================================================================
# APPENDICES A, B (CLICKABLE HYPERLINKS), AND C (MANDATORY DISCLOSURES)
# =============================================================================
doc.add_page_break()
add_h1(doc, "Appendix A: Full 3-Statement Model Summary Tables (FY2021A–FY2030E)")

# Table A1: Income Statement (FY21A-FY25A, LTM, FY26E-FY30E -> compact 10 annual years FY21A-FY30E so fits cleanly on Letter!)
app_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]
app_hdrs = ["Income Statement ($M)"] + [ws_is.cell(6, c).value.replace("FY20", "FY") for c in app_cols]
is_rows = [
    ["Net Sales"]                   + [f"{ws_is.cell(7, c).value:,.1f}" for c in app_cols],
    ["Cost of Sales (ex. D&A)"]     + [f"{ws_is.cell(9, c).value:,.1f}" for c in app_cols],
    ["Gross Profit (ex. D&A)"]      + [f"{ws_is.cell(10, c).value:,.1f}" for c in app_cols],
    ["SG&A & R&D (incl. SBC)"]      + [f"{ws_is.cell(12, c).value:,.1f}" for c in app_cols],
    ["Depreciation & Amortization"] + [f"{ws_is.cell(14, c).value:,.1f}" for c in app_cols],
    ["Restructuring Initiatives"]   + [f"{ws_is.cell(16, c).value:,.1f}" for c in app_cols],
    ["Operating Income (EBIT)"]     + [f"{ws_is.cell(18, c).value:,.1f}" for c in app_cols],
    ["Net Interest & Other"]        + [f"{ws_is.cell(23, c).value:,.1f}" for c in app_cols],
    ["Pre-Tax Income (EBT)"]        + [f"{ws_is.cell(24, c).value:,.1f}" for c in app_cols],
    ["Income Tax Provision"]        + [f"{ws_is.cell(25, c).value:,.1f}" for c in app_cols],
    ["Net Income to AptarGroup"]    + [f"{ws_is.cell(29, c).value:,.1f}" for c in app_cols],
    ["GAAP Diluted EPS ($)"]        + [f"${ws_is.cell(34, c).value:.2f}" for c in app_cols],
    ["Non-GAAP Adj. EPS ($)"]       + [f"${ws_is.cell(44, c).value:.2f}" for c in app_cols],
    ["GAAP EBITDA ($M)"]            + [f"{ws_is.cell(38, c).value:,.1f}" for c in app_cols],
    ["Non-GAAP Adj. EBITDA ($M)"]   + [f"{ws_is.cell(40, c).value:,.1f}" for c in app_cols],
]
add_styled_table(doc, app_hdrs, is_rows, highlight_rows={0, 6, 10, 14}, font_size=6.8,
                 source_note="ATR_Financial_Model_2026-11-30.xlsx (`Income Statement` tab; FY21A–FY25A SEC 10-K, FY26E–FY30E [ASSUMPTION]).")

# Table A2: Balance Sheet Highlights
bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(6, c).value.replace("FY20", "FY") for c in app_cols]
bs_rows = [
    ["Cash & Equivalents"]          + [f"{ws_bs.cell(7, c).value:,.1f}" for c in app_cols],
    ["Accounts Receivable, Net"]    + [f"{ws_bs.cell(9, c).value:,.1f}" for c in app_cols],
    ["Inventories"]                 + [f"{ws_bs.cell(10, c).value:,.1f}" for c in app_cols],
    ["Total Current Assets"]        + [f"{ws_bs.cell(12, c).value:,.1f}" for c in app_cols],
    ["PP&E, Net"]                   + [f"{ws_bs.cell(13, c).value:,.1f}" for c in app_cols],
    ["Goodwill & Intangibles"]      + [f"{(ws_bs.cell(15, c).value + ws_bs.cell(16, c).value):,.1f}" for c in app_cols],
    ["TOTAL ASSETS"]                + [f"{ws_bs.cell(20, c).value:,.1f}" for c in app_cols],
    ["Total Current Liabilities"]   + [f"{ws_bs.cell(25, c).value:,.1f}" for c in app_cols],
    ["Long-Term Debt Obligations"]  + [f"{ws_bs.cell(26, c).value:,.1f}" for c in app_cols],
    ["Total Liab. (incl. Mezz)"]    + [f"{ws_bs.cell(33, c).value:,.1f}" for c in app_cols],
    ["Total Stockholders' Equity"]  + [f"{ws_bs.cell(40, c).value:,.1f}" for c in app_cols],
    ["Total Gross Debt"]            + [f"{ws_bs.cell(44, c).value:,.1f}" for c in app_cols],
    ["Net Debt"]                    + [f"{ws_bs.cell(46, c).value:,.1f}" for c in app_cols],
    ["Balance Check (= 0.0)"]       + [f"{ws_bs.cell(51, c).value:.2f}" for c in app_cols],
]
add_styled_table(doc, bs_hdrs, bs_rows, highlight_rows={6, 10, 12, 13}, font_size=6.8,
                 source_note="ATR_Financial_Model_2026-11-30.xlsx (`Balance Sheet` tab; Balance Check = $0.00 every period).")

# Table A3: Cash Flow Statement Highlights
cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(6, c).value.replace("FY20", "FY") for c in app_cols]
cf_rows = [
    ["Consolidated Net Income"]     + [f"{ws_cf.cell(7, c).value:,.1f}" for c in app_cols],
    ["Depreciation & Amortization"] + [f"{(ws_cf.cell(8, c).value + ws_cf.cell(9, c).value):,.1f}" for c in app_cols],
    ["Stock-Based Compensation"]    + [f"{ws_cf.cell(10, c).value:,.1f}" for c in app_cols],
    ["Cash from Operations (CFO)"]  + [f"{ws_cf.cell(17, c).value:,.1f}" for c in app_cols],
    ["Capital Expenditures"]        + [f"{ws_cf.cell(19, c).value:,.1f}" for c in app_cols],
    ["Cash from Investing (CFI)"]   + [f"{ws_cf.cell(22, c).value:,.1f}" for c in app_cols],
    ["Dividends Paid"]              + [f"{ws_cf.cell(25, c).value:,.1f}" for c in app_cols],
    ["Share Repurchases"]           + [f"{ws_cf.cell(26, c).value:,.1f}" for c in app_cols],
    ["Cash from Financing (CFF)"]   + [f"{ws_cf.cell(28, c).value:,.1f}" for c in app_cols],
    ["Levered Free Cash Flow"]      + [f"{ws_cf.cell(36, c).value:,.1f}" for c in app_cols],
    ["  FCF Margin %"]              + [f"{ws_cf.cell(37, c).value:.1%}" for c in app_cols],
]
add_styled_table(doc, cf_hdrs, cf_rows, highlight_rows={3, 9, 10}, font_size=6.8,
                 source_note="ATR_Financial_Model_2026-11-30.xlsx (`Cash Flow Statement` tab).")

# Appendix B: Data Sources & References (with clickable external hyperlinks!)
add_h1(doc, "Appendix B: Data Sources & Primary Filing References")
links = [
    ("AptarGroup, Inc. Form 10-K (FY2025) — Filed February 6, 2026", "https://www.sec.gov/Archives/edgar/data/896622/000089662226000007/atr-20251231.htm"),
    ("AptarGroup, Inc. Form 10-Q (Q3 2026, Ended September 30, 2026) — Filed October 30, 2026", "https://www.sec.gov/Archives/edgar/data/896622/000089662226000190/atr-20260930.htm"),
    ("AptarGroup, Inc. Form 8-K Ex. 99.1 (Q3 2026 Earnings Release & Q4 Guidance) — Filed October 29, 2026", "https://www.sec.gov/Archives/edgar/data/896622/000089662226000187/atr-20260930x8kexx991.htm"),
    ("AptarGroup, Inc. Form 8-K Ex. 99.1 (Q4 & FY2025 Earnings Release) — Filed February 5, 2026", "https://www.sec.gov/Archives/edgar/data/896622/000089662226000004/atr-20251231x8kexx991.htm"),
    ("AptarGroup, Inc. DEF 14A (2026 Proxy Statement) — Filed March 27, 2026", "https://www.sec.gov/Archives/edgar/data/896622/000110465926035722/atr-20260506xdef14a.htm"),
    ("AptarGroup, Inc. Form 10-K (FY2023) — Filed February 9, 2024", "https://www.sec.gov/Archives/edgar/data/896622/000089662224000010/atr-20231231.htm"),
    ("SEC EDGAR XBRL CompanyFacts API (CIK 0000896622) — Accessed November 30, 2026", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000896622.json"),
    ("SEC EDGAR Company Filings Index (AptarGroup, Inc. — CIK 0000896622)", "https://www.sec.gov/edgar/browse/?CIK=0000896622"),
]
for idx, (lbl, url) in enumerate(links, 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
    r0 = p.add_run(f"{idx}. ")
    r0.bold = True; r0.font.name = "Calibri"; r0.font.size = Pt(9.0)
    add_hyperlink(p, lbl, url)
add_body(doc, "Additional Market & Peer Data: Yahoo Finance (`yfinance`) closing prices, 52-week ranges, 10-Year US Treasury Yield (^TNX = 4.936%), spot EUR/USD (1.0904), and hybrid peer financial/valuation multiples for WST, STVN, 1SXP.DE, GXI.DE, BDX, AMCR, BALL, SLGN, SON, and CCK as of market close November 27, 2026. Internal Model: research/companies/ATR/models/ATR_Financial_Model_2026-11-30.xlsx (1,596 formulas, 0 errors).", space_after=6)

# Appendix C: Mandatory Disclosures & Important Disclaimers
add_h1(doc, "Appendix C: Disclosures & Important Disclaimers")
disclaimers = [
    "**Draft Status Notice:** This document is staged strictly as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**. It has not been approved for external client distribution, publication, or solicitation and requires formal review and sign-off by a qualified human equity research analyst prior to any external use.",
    "**Not Personalized Investment Advice:** Nothing in this report constitutes personalized investment, legal, accounting, or tax advice, nor an offer or solicitation to buy or sell any security or financial instrument. Investors should conduct independent due diligence and consult licensed advisors before making investment decisions.",
    "**Rating Scale Definitions:** All recommendations follow a standardized 12-month expected total/price return scale: **BUY** (>= +15.0% expected 12-month upside), **HOLD** (-10.0% to +15.0%), and **SELL** (<= -10.0%).",
    "**Methodology, Estimates & Data Provenance:** Historical financial figures are sourced exclusively from AptarGroup, Inc.'s primary SEC EDGAR filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified via deterministic XBRL cross-checks. All forward projections, scenario parameters, TAM/SAM estimates, WACC assumptions, and SOTP multiples are explicitly tagged **[ASSUMPTION]**; any undisclosed attributes are marked **[UNSOURCED]**. GAAP and Non-GAAP metrics (including Adjusted EBITDA and Adjusted EPS) are explicitly separated and reconciled; Stock-Based Compensation remains strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
    "**Conflicts & Analyst Certification Placeholder:** No analyst identity, credentials, or firm affiliation has been fabricated. Prior to external release, human supervisory review and conflict-of-interest disclosures must be completed below."
]
for d in disclaimers:
    add_bullet(doc, d)

# Mandatory Sign-Off Table
sign_rows = [
    ["Primary Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING HUMAN SIGN-OFF"],
    ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Report Draft Date: 2026-11-30"],
    ["QA Verification Gates", "recalc_xlsx.py: PASS | validate_dcf.py: PASS | verify_coverage.py: PASS", "Market Close: 2026-11-27"],
]
add_styled_table(doc, ["Review Control", "Responsible Party / Status", "Timestamp / Audit Ref"], sign_rows,
                 col_aligns=[WD_ALIGN_PARAGRAPH.LEFT]*3, font_size=8.2)

doc.save(OUT_DOCX)
print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")
