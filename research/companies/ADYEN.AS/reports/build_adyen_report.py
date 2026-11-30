#!/usr/bin/env python3
"""
Institutional Equity Research Initiation Report Assembler (.docx)
Adyen N.V. (Euronext Amsterdam: ADYEN.AS) — As of November 28, 2026

Reads:
  - Cached Excel model values (data_only=True) from ADYEN_Financial_Model_2026-11-28.xlsx
  - Task 1 research prose from ADYEN_Research_Document_2026-11-28.md
  - Task 3 valuation prose from ADYEN_Valuation_Analysis_2026-11-28.md
  - 21 publication-grade 300 DPI PNG charts from research/companies/ADYEN.AS/reports/charts/

Outputs:
  - research/companies/ADYEN.AS/reports/ADYEN_Initiation_Report_2026-11-28.docx
"""

import os
import re
import openpyxl
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# ---------------------------------------------------------------------------
# Paths & Constants
# ---------------------------------------------------------------------------
REPO_ROOT = "/home/antigravity/edipal/equity-research"
BASE_DIR = os.path.join(REPO_ROOT, "research/companies/ADYEN.AS")
MODEL_PATH = os.path.join(BASE_DIR, "models/ADYEN_Financial_Model_2026-11-28.xlsx")
RESEARCH_MD = os.path.join(BASE_DIR, "reports/ADYEN_Research_Document_2026-11-28.md")
VALUATION_MD = os.path.join(BASE_DIR, "reports/ADYEN_Valuation_Analysis_2026-11-28.md")
CHART_DIR = os.path.join(BASE_DIR, "reports/charts")
OUT_DOCX = os.path.join(BASE_DIR, "reports/ADYEN_Initiation_Report_2026-11-28.docx")

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_STEEL = "2E75B6"
HEX_ICE = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_BORDER = "CBD5E1"
HEX_DRAFT_BG = "FEF2F2"
HEX_DRAFT_TXT = "B91C1C"
HEX_CALLOUT_BG = "F0F6FC"
HEX_GREEN = "1E7E34"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_STEEL = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x64, 0x74, 0x8B)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_GREEN = RGBColor(0x1E, 0x7E, 0x34)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_NAME = "Calibri"

# ---------------------------------------------------------------------------
# Low-level XML Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, border_color=HEX_NAVY, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text, font_size=8, color=RGB_MUTED, bold=False):
    run = paragraph.add_run()
    run.font.name = FONT_NAME
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    run.bold = bold
    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_text} "
    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")
    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")
    run._r.append(fldBegin)
    run._r.append(instrText)
    run._r.append(fldSep)
    run._r.append(fldEnd)


def add_hyperlink(paragraph, url, text, font_size=9.5, color_hex="1D4ED8"):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    col = OxmlElement("w:color")
    col.set(qn("w:val"), color_hex)
    rPr.append(col)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_bottom_border(paragraph, color_hex=HEX_NAVY, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


# ---------------------------------------------------------------------------
# Rich Inline Markdown-to-Word Run Renderer (Zero Raw Markdown Tokens)
# ---------------------------------------------------------------------------
TOKEN_RE = re.compile(
    r'(\[([^\]]+)\]\((https?://[^\)]+)\)'   # [text](url)
    r'|\*\*([^\*]+)\*\*'                     # **bold**
    r'|\*([^\*]+)\*'                         # *italic*
    r'|`([^`]+)`)'                           # `code`
)


def append_formatted_runs(p, text, base_size=9.8, base_color=RGB_DARK, base_bold=False):
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = FONT_NAME
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
        if m.group(2) and m.group(3):  # hyperlink
            add_hyperlink(p, m.group(3), m.group(2).replace("`", ""), font_size=base_size)
        elif m.group(4):  # bold
            r = p.add_run(m.group(4).replace("`", ""))
            r.font.name = FONT_NAME
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.bold = True
        elif m.group(5):  # italic
            r = p.add_run(m.group(5).replace("`", ""))
            r.font.name = FONT_NAME
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = True
            r.bold = base_bold
        elif m.group(6):  # inline code -> clean styled text (no backticks)
            r = p.add_run(m.group(6))
            r.font.name = FONT_NAME
            r.font.size = Pt(base_size)
            r.font.color.rgb = RGB_NAVY
            r.bold = base_bold
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:].replace("`", ""))
        r.font.name = FONT_NAME
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = base_bold


def clean_plain(text):
    """Strip markdown tokens cleanly for table headers/cells."""
    text = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', text)
    text = text.replace("**", "").replace("`", "")
    text = re.sub(r'(?<!\w)\*([^\*]+)\*(?!\w)', r'\1', text)
    return text.strip()


# ---------------------------------------------------------------------------
# Styled Document Elements
# ---------------------------------------------------------------------------
def add_section_h1(doc, title, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(14.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    add_bottom_border(p, HEX_NAVY, sz="12")
    return p


def add_section_h2(doc, title):
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(11.5)
        r.font.bold = True
        r.font.color.rgb = RGB_STEEL
    return p


def add_section_h3(doc, title):
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = FONT_NAME
        r.font.size = Pt(10.2)
        r.font.bold = True
        r.font.color.rgb = RGB_DARK
    return p


def add_body_para(doc, text, space_after=5, font_size=9.6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    append_formatted_runs(p, text, base_size=font_size, base_color=RGB_DARK)
    return p


def add_bullet_para(doc, text, symbol="•", font_size=9.5, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    sym = p.add_run(f"{symbol} ")
    sym.font.name = FONT_NAME
    sym.font.size = Pt(font_size)
    sym.font.color.rgb = RGB_NAVY
    sym.bold = True
    append_formatted_runs(p, text, base_size=font_size, base_color=RGB_DARK)
    return p


def add_callout_box(doc, title, body_text, fill_hex=HEX_CALLOUT_BG, border_hex=HEX_STEEL):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.8)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title)
    rt.font.name = FONT_NAME
    rt.font.size = Pt(9.8)
    rt.bold = True
    rt.font.color.rgb = RGB_NAVY
    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.13
    append_formatted_runs(p2, body_text, base_size=9.2, base_color=RGB_DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_chart_figure(doc, filename, fig_num, caption, source_line, width_in=5.85):
    img_path = os.path.join(CHART_DIR, filename)
    if not os.path.exists(img_path):
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    # Caption above (keep_with_next so caption never splits from chart)
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(6)
    pc.paragraph_format.space_after = Pt(2)
    pc.paragraph_format.keep_with_next = True
    r1 = pc.add_run(f"Figure {fig_num}: ")
    r1.font.name = FONT_NAME
    r1.font.size = Pt(9.2)
    r1.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = pc.add_run(caption)
    r2.font.name = FONT_NAME
    r2.font.size = Pt(9.2)
    r2.bold = True
    r2.font.color.rgb = RGB_DARK

    pi = doc.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.paragraph_format.space_before = Pt(0)
    pi.paragraph_format.space_after = Pt(2)
    pi.paragraph_format.keep_with_next = True
    pi.add_run().add_picture(img_path, width=Inches(min(width_in, 6.0)))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(0)
    ps.paragraph_format.space_after = Pt(7)
    rs = ps.add_run(source_line)
    rs.font.name = FONT_NAME
    rs.font.size = Pt(7.8)
    rs.italic = True
    rs.font.color.rgb = RGB_MUTED


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1,
                     bold_rows=None, highlight_rows=None, font_size=8.0,
                     title=None, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = FONT_NAME
        rt.font.size = Pt(9.4)
        rt.bold = True
        rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_plain(str(h)))
        r.font.name = FONT_NAME
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = i in highlight_rows
        is_bold = i in bold_rows or is_hl
        fill = HEX_ICE if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = clean_plain(str(val))
            r = p.add_run(txt)
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.bold = is_bold or (j == 0 and is_hl)
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(source_note)
        rs.font.name = FONT_NAME
        rs.font.size = Pt(7.6)
        rs.italic = True
        rs.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


# ---------------------------------------------------------------------------
# Markdown Parser (Converts Task 1 & Task 3 MD -> Native Word Sections)
# ---------------------------------------------------------------------------
def parse_md_table(lines, start_idx):
    tbl_lines = []
    i = start_idx
    while i < len(lines) and lines[i].strip().startswith("|"):
        tbl_lines.append(lines[i].strip())
        i += 1
    if len(tbl_lines) < 2:
        return None, None, i
    headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
    rows = []
    for ln in tbl_lines[2:]:
        cells = [c.strip() for c in ln.strip("|").split("|")]
        if len(cells) < len(headers):
            cells += [""] * (len(headers) - len(cells))
        rows.append(cells[:len(headers)])
    return headers, rows, i


def render_md_section(doc, lines, start_idx, end_idx, heading_offset=1,
                      inline_charts=None, figure_counter=None):
    """
    Render markdown lines[start_idx:end_idx] into native Word elements.
    inline_charts: dict mapping substring of heading text -> list of
      (filename, caption, source_line) tuples to insert right after that subsection's prose.
    """
    inline_charts = inline_charts or {}
    pending_charts = []

    def flush_pending_charts():
        nonlocal pending_charts
        for fn, cap, src in pending_charts:
            figure_counter[0] += 1
            add_chart_figure(doc, fn, figure_counter[0], cap, src)
        pending_charts = []

    i = start_idx
    while i < end_idx:
        raw = lines[i]
        s = raw.strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith(">"):
            # blockquote -> callout or italic note
            quote_lines = []
            while i < end_idx and lines[i].strip().startswith(">"):
                quote_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            qtxt = " ".join(quote_lines)
            add_callout_box(doc, "Analytical Note", qtxt)
            continue
        if s.startswith("#"):
            # Flush charts attached to previous subsection before starting a new heading
            flush_pending_charts()
            m = re.match(r'^(#+)\s+(.*)$', s)
            lvl = len(m.group(1))
            htxt = clean_plain(m.group(2))
            eff = lvl + heading_offset
            if eff <= 2:
                add_section_h2(doc, htxt)
            else:
                add_section_h3(doc, htxt)
            for key, clist in inline_charts.items():
                if key.lower() in htxt.lower():
                    pending_charts.extend(clist)
            i += 1
            continue
        if s.startswith("|"):
            headers, rows, next_i = parse_md_table(lines, i)
            if headers and rows:
                ncols = len(headers)
                total_w = 6.9
                if ncols == 2:
                    cw = [2.2, 4.7]
                    ra = 99
                elif ncols == 3:
                    cw = [2.0, 2.2, 2.7]
                    ra = 99
                elif ncols == 4:
                    cw = [1.8, 1.5, 1.6, 2.0]
                    ra = 99
                elif ncols == 5:
                    cw = [1.8, 1.1, 1.1, 1.1, 1.8]
                    ra = 1
                else:
                    first_w = min(2.0, total_w * 0.28)
                    rest_w = (total_w - first_w) / (ncols - 1)
                    cw = [first_w] + [rest_w] * (ncols - 1)
                    ra = 1
                # Detect bold / highlight summary rows
                hl_r = []
                b_r = []
                for idx_r, rdata in enumerate(rows):
                    c0 = clean_plain(rdata[0]).lower()
                    if any(k in c0 for k in ["total", "blended", "published", "median", "adyen n.v.", "probability-weighted", "implied equity value", "implied share price", "wacc", "true corporate"]):
                        hl_r.append(idx_r)
                    elif rdata[0].strip().startswith("**"):
                        b_r.append(idx_r)
                fsize = 7.4 if ncols >= 7 else (7.8 if ncols >= 5 else 8.2)
                add_styled_table(
                    doc, headers, rows, col_widths=cw, right_align_from=ra,
                    bold_rows=b_r, highlight_rows=hl_r, font_size=fsize
                )
            i = next_i
            continue
        if re.match(r'^[-*]\s+', s):
            btxt = re.sub(r'^[-*]\s+', '', s)
            add_bullet_para(doc, btxt, symbol="•")
            i += 1
            continue
        if re.match(r'^\d+\.\s+', s):
            m = re.match(r'^(\d+\.)\s+(.*)$', s)
            add_bullet_para(doc, m.group(2), symbol=m.group(1))
            i += 1
            continue
        # Regular paragraph (join consecutive wrapped lines if any)
        para_parts = [s]
        i += 1
        while i < end_idx:
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", ">", "---")) or re.match(r'^([-*]|\d+\.)\s+', nxt):
                break
            para_parts.append(nxt)
            i += 1
        add_body_para(doc, " ".join(para_parts))

    flush_pending_charts()


# ---------------------------------------------------------------------------
# Formatting Helpers for Excel-Extracted Tables
# ---------------------------------------------------------------------------
def fmt_eur_m(v):
    if v is None or v == "-":
        return "—"
    v = float(v)
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_eur_0(v):
    if v is None or v == "-":
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v):
    if v is None or v == "-":
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_bps(v):
    if v is None or v == "-":
        return "—"
    return f"{float(v):.2f}"


def fmt_eps(v):
    if v is None or v == "-":
        return "—"
    return f"€{float(v):.2f}"


def fmt_x(v):
    if v is None or v == "-":
        return "—"
    return f"{float(v):.1f}x"


# ---------------------------------------------------------------------------
# Main Document Assembly
# ---------------------------------------------------------------------------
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

    # Anchor metrics directly from recalculated workbook
    curr_px = float(ws_val["C13"].value)       # 882.60
    pub_tp = float(ws_val["C12"].value)        # 1145.00
    blended_tp = float(ws_val["C11"].value)    # 1147.49
    upside = float(ws_val["G12"].value)        # 0.2973
    rating = str(ws_val["C14"].value)          # BUY
    mkt_cap = float(ws_dcf["C14"].value)       # 28055.2
    own_cash = float(ws_dcf["C18"].value)      # 4266.4
    fvpl_inv = float(ws_dcf["C19"].value)      # 16.7
    leases = float(ws_dcf["C15"].value)        # 409.4
    true_ev = mkt_cap + leases - own_cash - fvpl_inv  # 24181.5
    dil_sh = float(ws_dcf["C13"].value)        # 31.787
    wacc = float(ws_wacc["C30"].value)         # 0.092276
    perp_tp = float(ws_dcf["C58"].value)       # 1028.18
    exit_tp = float(ws_dcf["C70"].value)       # 1325.23
    bear_tp = float(ws_val["G19"].value)       # 787.77
    bull_tp = float(ws_val["G21"].value)       # 1474.18
    pw_tp = float(ws_val["G22"].value)         # 1122.90

    doc = Document()

    # Configure page setup (Letter, 0.75" left/right, 0.7" top/bottom -> 7.0" printable width)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.top_margin = Inches(0.68)
        section.bottom_margin = Inches(0.68)
        section.different_first_page_header_footer = True

        # Running header (Pages 2+)
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Adyen N.V. (Euronext Amsterdam: ADYEN.AS)  |  Initiating Coverage  |  November 28, 2026")
        hr.font.name = FONT_NAME
        hr.font.size = Pt(8)
        hr.font.color.rgb = RGB_MUTED
        add_bottom_border(hp, HEX_BORDER, sz="4")

        # Running footer (Pages 2+)
        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = FONT_NAME
        fr1.font.size = Pt(7.8)
        fr1.bold = True
        fr1.font.color.rgb = RGB_RED
        add_field(fp, "PAGE", font_size=7.8, color=RGB_MUTED, bold=True)
        fr2 = fp.add_run(" of ")
        fr2.font.name = FONT_NAME
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp, "NUMPAGES", font_size=7.8, color=RGB_MUTED, bold=True)

        # First-page footer
        fp1 = section.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page 1")
        fr_f1.font.name = FONT_NAME
        fr_f1.font.size = Pt(7.8)
        fr_f1.bold = True
        fr_f1.font.color.rgb = RGB_RED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(9.6)
    normal.font.color.rgb = RGB_DARK

    # =======================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =======================================================================
    # Mandatory DRAFT Compliance Banner
    banner_tbl = doc.add_table(rows=1, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = banner_tbl.cell(0, 0)
    bc.width = Inches(7.0)
    set_cell_shading(bc, HEX_DRAFT_BG)
    set_cell_margins(bc, top=45, bottom=45, left=80, right=80)
    set_box_borders(banner_tbl, border_color=HEX_DRAFT_TXT, sz="8")
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = FONT_NAME
    br.font.size = Pt(9.2)
    br.bold = True
    br.font.color.rgb = RGB_RED

    # Report Type & Company Header
    p_type = doc.add_paragraph()
    p_type.paragraph_format.space_before = Pt(6)
    p_type.paragraph_format.space_after = Pt(1)
    r_type = p_type.add_run("INITIATING COVERAGE  |  EUROPEAN FINTECH & GLOBAL PAYMENTS")
    r_type.font.name = FONT_NAME
    r_type.font.size = Pt(9.5)
    r_type.bold = True
    r_type.font.color.rgb = RGB_STEEL

    p_co = doc.add_paragraph()
    p_co.paragraph_format.space_before = Pt(0)
    p_co.paragraph_format.space_after = Pt(2)
    r_co = p_co.add_run("Adyen N.V. (Euronext Amsterdam: ADYEN.AS)")
    r_co.font.name = FONT_NAME
    r_co.font.size = Pt(18.5)
    r_co.bold = True
    r_co.font.color.rgb = RGB_NAVY

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(6)
    r_sub = p_sub.add_run(
        "The Margin Reset Is Cyclical Reinvestment, Not Moat Erosion — Initiating at BUY with €1,145 Target (+29.7%)"
    )
    r_sub.font.name = FONT_NAME
    r_sub.font.size = Pt(10.8)
    r_sub.italic = True
    r_sub.bold = True
    r_sub.font.color.rgb = RGB_DARK
    add_bottom_border(p_sub, HEX_NAVY, sz="12")

    # Rating & Market Data Summary Box (2-row / 6-col clean scorecard)
    meta_tbl = doc.add_table(rows=3, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.autofit = False
    set_box_borders(meta_tbl, border_color=HEX_NAVY, sz="8")
    meta_widths = [1.55, 1.95, 1.75, 1.75]
    meta_data = [
        ("RATING", f"{rating} (12M Target: €{pub_tp:,.0f})", "Current Price (Nov 27, 2026)", f"€{curr_px:,.2f}"),
        ("Implied 12M Return", f"+{upside*100:.1f}% (Div. Yield: 0.0%)", "52-Week Trading Range", "€772.40 – €1,485.00"),
        ("Diluted Mkt Cap / True EV", f"€{mkt_cap/1000:.2f}B / €{true_ev/1000:.2f}B*", "Analyst / Report Date", "[ANALYST NAME — REVIEW REQUIRED] | Nov 28, 2026"),
    ]
    for r_i, (k1, v1, k2, v2) in enumerate(meta_data):
        row = meta_tbl.rows[r_i]
        set_row_cant_split(row)
        vals = [k1, v1, k2, v2]
        for c_i, txt in enumerate(vals):
            cell = row.cells[c_i]
            cell.width = Inches(meta_widths[c_i])
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            if r_i == 0 and c_i in (0, 1):
                set_cell_shading(cell, HEX_NAVY)
            elif c_i in (0, 2):
                set_cell_shading(cell, HEX_ICE)
            else:
                set_cell_shading(cell, "FFFFFF")
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(txt)
            r.font.name = FONT_NAME
            r.font.size = Pt(8.5 if c_i == 3 and r_i == 2 else 8.8)
            if r_i == 0 and c_i in (0, 1):
                r.bold = True
                r.font.color.rgb = RGB_WHITE
            elif c_i in (0, 2):
                r.bold = True
                r.font.color.rgb = RGB_NAVY
            elif r_i == 1 and c_i == 1:
                r.bold = True
                r.font.color.rgb = RGB_GREEN
            else:
                r.bold = (c_i == 1)
                r.font.color.rgb = RGB_DARK

    p_fn = doc.add_paragraph()
    p_fn.paragraph_format.space_before = Pt(2)
    p_fn.paragraph_format.space_after = Pt(4)
    r_fn = p_fn.add_run(
        "*True Corporate EV (€24.18B) strictly excludes €7.49B of pass-through merchant settlement float and €0.33B restricted cash; "
        "Accounting: EU-IFRS (EUR), FY ends Dec 31. Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%."
    )
    r_fn.font.name = FONT_NAME
    r_fn.font.size = Pt(7.4)
    r_fn.italic = True
    r_fn.font.color.rgb = RGB_MUTED

    # Figure 1 on Page 1 (compact 5.3" so Tear Sheet stays ultra-crisp)
    add_chart_figure(
        doc,
        "chart_01_stock_price_performance.png",
        1,
        "Adyen N.V. (ADYEN.AS) — 24-Month Share Price vs. EURO STOXX 50 & Key 2026 Events",
        "Source: Yahoo Finance (Euronext Amsterdam close Nov 27, 2026), Adyen Investor Relations, Analyst Target [ASSUMPTION].",
        width_in=5.35,
    )

    # Four Quantified Investment Highlights Bullets
    p_ih = doc.add_paragraph()
    p_ih.paragraph_format.space_before = Pt(2)
    p_ih.paragraph_format.space_after = Pt(3)
    r_ih = p_ih.add_run("INVESTMENT HIGHLIGHTS")
    r_ih.font.name = FONT_NAME
    r_ih.font.size = Pt(9.8)
    r_ih.bold = True
    r_ih.font.color.rgb = RGB_NAVY

    p1_bullets = [
        "**Initiating Coverage at BUY with a €1,145.00 12-Month Target Price (+29.7% Upside):** Following a ~40% YTD share-price drawdown driven by management's October 2026 decision to drop its >55% by 2028 EBITDA margin target and Co-CEO Pieter van der Does's planned year-end retirement, Adyen trades at **13.9x FY27E True EV/EBITDA** and **20.7x FY27E P/E** — a 34% discount to high-quality payments compounders despite a Rule of 71 financial profile.",
        "**Single-Codebase + Global Banking-License Moat Powering 20%+ Growth:** Q3 2026 net revenue accelerated to **€738.1M (+23% YoY / +22% CC)** on **€451.1B (+30% YoY)** processed volume with <1% churn. Unified Commerce (+29% YoY) and Platforms (+46% YoY) expand from 43.5% of net revenue (FY25A) to 55.3% (FY30E), driving an **18.0% 5-year Net Revenue CAGR** to **€5.40B** [ASSUMPTION].",
        "**Historic 2026 M&A (Talon.One €750M & Orb $335M) Defends Yield & Deepens Lock-In:** Moving up the enterprise stack into omnichannel loyalty and AI-native usage-based billing cushions Digital volume-tier take-rate compression while retaining disciplined IFRS cost controls (SBC strictly expensed at **2.6%–3.0%** of net revenue; EBITDA margin troughs at **50.0% in FY26E** and rebounds to **55.0% by FY30E** [ASSUMPTION]).",
        "**Fortress Payments-Bank Balance Sheet & Conservative DCF Floor:** Excluding **€7.49B of pass-through merchant settlement float**, Adyen holds **€4.27B of own unrestricted corporate cash** and zero financial debt (S&P `A-` Positive). Our blended target weights 70% DCF (WACC **9.23%**, excluding €265M–€448M/yr of float interest income) and 30% Peer Multiples, offering a **6.2x Bull/Bear skew** (€1,474 Bull vs. €788 Bear).",
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, symbol="■", font_size=8.6, space_after=2.5)

    # Page 1 Financial Summary Table (FY2023A – FY2028E)
    cols_p1 = [4, 5, 6, 7, 8, 9]  # D=FY23A .. I=FY28E
    hdr_p1 = ["Financial Summary (€M, IFRS)"] + [ws_is.cell(4, c).value for c in cols_p1]
    rows_p1 = [
        ["Processed Volume (€B)"] + [fmt_eur_0(ws_rev.cell(11, c).value) for c in cols_p1],
        ["Net Revenue (€M)"] + [fmt_eur_m(ws_is.cell(12, c).value) for c in cols_p1],
        ["  Net Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(13, c).value) for c in cols_p1],
        ["Blended Net Take Rate (bps)"] + [fmt_bps(ws_rev.cell(23, c).value) for c in cols_p1],
        ["IFRS EBITDA (€M)"] + [fmt_eur_m(ws_is.cell(24, c).value) for c in cols_p1],
        ["  EBITDA Margin (% Net Rev)"] + [fmt_pct(ws_is.cell(25, c).value) for c in cols_p1],
        ["Diluted EPS (EUR)"] + [fmt_eps(ws_is.cell(38, c).value) for c in cols_p1],
        ["Management Free Cash Flow (€M)"] + [fmt_eur_m(ws_cf.cell(32, c).value) for c in cols_p1],
        ["True EV / EBITDA (at €882.60)"] + [fmt_x(true_ev / float(ws_is.cell(24, c).value)) for c in cols_p1],
        ["P / E (Diluted, at €882.60)"] + [fmt_x(curr_px / float(ws_is.cell(38, c).value)) for c in cols_p1],
    ]
    add_styled_table(
        doc, hdr_p1, rows_p1,
        col_widths=[2.20, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        right_align_from=1, bold_rows=[1, 4, 6], highlight_rows=[8, 9], font_size=7.7,
        title="Table 1: Key Financial Metrics & Implied Valuation Multiples (FY2023A–FY2028E)",
        source_note="Source: Adyen FY2023–FY2025 Annual Reports, H1 2026 Interim Report, Q3 2026 Update, Analyst Model [ASSUMPTION]."
    )

    # =======================================================================
    # PAGE 2: SUMMARY FINANCIALS & TABLE OF CONTENTS
    # =======================================================================
    add_section_h1(doc, "Table of Contents", page_break=False)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(4)
    rn = p_toc_note.add_run("Automated Word Table of Contents (right-click -> Update Field in Word if edited):")
    rn.font.name = FONT_NAME
    rn.font.size = Pt(8.5)
    rn.italic = True
    rn.font.color.rgb = RGB_MUTED

    p_toc = doc.add_paragraph()
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', font_size=9.5, color=RGB_DARK)

    toc_roadmap = [
        ["Section 1", "Investment Thesis, Asymmetric Risk/Reward & Key Risks", "4 Thesis Pillars, Bull/Bear Skew, 10 Categorized Risks"],
        ["Section 2", "Company 101 — Business Model, History, Management & Competitive Moat", "Single Codebase, Banking Licenses, Talon.One & Orb, TAM, 8 Peers"],
        ["Section 3", "Financial Analysis, Payments-Bank Accounting, Projections & Scenarios", "Net vs. Gross Rev, Own Cash vs. Float, 3-Statement Model, Bear/Base/Bull"],
        ["Section 4", "Valuation Analysis, Sensitivity Matrices & Catalysts", "WACC (9.23%), Perpetuity & Exit DCF, 9-Peer Comps, Football Field"],
        ["Appendix A", "Extended Financial Summary & Operating KPIs (FY2022A–FY2030E)", "Full 9-Year Model Output Reference"],
        ["Appendix B", "Data Sources & References", "Dated Primary EU-IFRS Filings, Press Releases & Market Feeds"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Draft Compliance Notice, Tagging Standards & Analyst Sign-Off"],
    ]
    add_styled_table(
        doc,
        ["Section", "Title", "Key Topics & Deliverables"],
        toc_roadmap,
        col_widths=[1.0, 2.9, 3.1],
        right_align_from=99, font_size=8.5,
        title="Report Navigation & Section Roadmap",
        source_note="All tables and charts are synchronized with ADYEN_Financial_Model_2026-11-28.xlsx (recalc_xlsx & validate_dcf PASS)."
    )

    figure_counter = [1]  # Fig 1 already placed on Page 1

    # =======================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =======================================================================
    add_section_h1(doc, "1. Investment Thesis & Key Risks", page_break=True)

    add_body_para(
        doc,
        "We initiate coverage of **Adyen N.V. (Euronext Amsterdam: ADYEN.AS)** with a **BUY** rating and a **12-month target price of €1,145.00**, "
        "implying **+29.7% upside** from the November 27, 2026 Euronext Amsterdam close of **€882.60** (zero dividend yield). "
        "Shares have declined roughly **40% year-to-date** (52-week range **€772.40 – €1,485.00**) following two sentiment shocks in autumn 2026: "
        "(1) management's October 28, 2026 Q3 Business Update discontinuing its medium-term `>55% by 2028` EBITDA margin target while lowering FY2026E "
        "EBITDA margin guidance to **50%** and raising CapEx to **7%** to absorb the July 1, 2026 acquisitions of **Talon.One (€750M)** and **Orb ($335M)** "
        "and pull forward 2027 data-center infrastructure; and (2) the November 23, 2026 announcement that Co-Founder & Co-CEO **Pieter van der Does** "
        "will retire on December 31, 2026, leaving Co-CEO **Ingo Uytdehaage** as sole CEO alongside incoming CFO **Niclas Neglén** (ex-Klarna, effective February 1, 2027)."
    )

    add_body_para(
        doc,
        "In our institutional assessment, the market has over-penalized a **voluntary, high-ROIC reinvestment cycle** as if it were structural moat impairment. "
        "Underlying commercial momentum is actually accelerating: Q3 2026 net revenue rose **+23% YoY (+22% constant currency)** to **€738.1M** on **€451.1B (+30% YoY)** "
        "processed volume, led by **Unified Commerce (+29% YoY)** and **Platforms (+46% YoY)**. Stripping out **€7.49B of pass-through merchant settlement float** "
        "from Adyen's regulated Dutch bank balance sheet reveals **€4.27B of own unrestricted corporate cash**, zero financial debt, and a **True Corporate Enterprise Value "
        "of €24.18B** — valuing Adyen at just **16.9x FY26E** and **13.9x FY27E True EV/EBITDA** (and **20.7x FY27E Diluted P/E**), a **34% discount** to high-quality "
        "global payments compounders (Visa, Mastercard, Corpay, Toast at **25.4x median**)."
    )

    add_section_h2(doc, "Four Pillars of Our BUY Thesis")
    thesis_pillars = [
        "**Pillar 1 — Irreplaceable Single-Codebase & Global Banking-License Moat Sustaining 18%–21% Growth:** Adyen is the only global enterprise acquirer engineered organically from a single codebase without legacy M&A stitchwork, combined with direct banking licenses across the EU (DNB/ECB), U.S. (OCC Federal Branch), and U.K. (PRA/FCA) plus direct local acquiring in 45+ markets. Because Adyen controls gateway, risk (Adyen Uplift), acquiring, and payout rails end-to-end, merchants achieve measurable authorization-rate uplifts (+1%–2% conversion) and **<1% annual volume churn**. We model an **18.0% FY25A–FY30E Net Revenue CAGR** to **€5.40B** [ASSUMPTION].",
        "**Pillar 2 — Mix Shift Toward Unified Commerce & Platforms + Software Stack Expansion (Talon.One & Orb):** While Digital online processing faces tiered enterprise volume compression, Unified Commerce (499 enterprise omnichannel merchants at scale; 878k transacting terminals) and Platforms (46 platforms >€1B/yr; 312k active business customers, +48% YoY) are compounding at 25%–45% annually and expand from **43.5% of net revenue in FY25A to 55.3% by FY30E** [ASSUMPTION]. The €1.05B combined acquisitions of Talon.One (enterprise loyalty/promotions) and Orb (AI-native usage-based billing) push Adyen upstream into pre-transaction software workflows, cushioning blended take rates (**16.37 bps FY26E -> 15.67 bps FY30E**).",
        "**Pillar 3 — Cyclical Reinvestment Margin Trough, Best-in-Class IFRS Discipline & 85%+ FCF Conversion:** Unlike U.S. fintech peers that strip out 10%–15% of revenue in stock-based compensation from Adjusted EBITDA, Adyen reports clean EU-IFRS EBITDA with **SBC strictly expensed at just 2.6%–3.0% of net revenue** [ASSUMPTION]. Even after absorbing Talon.One/Orb (~399 FTEs) and accelerated U.S. enterprise hiring, we model IFRS EBITDA margin troughing at **50.0% in FY26E** and expanding systematically to **55.0% by FY30E**, while CapEx normalizes from 7.0% in FY26E back to ~4.8%–5.3% in FY27E–FY30E — generating **€8.6B+ of cumulative Management FCF** over FY26E–FY30E.",
        "**Pillar 4 — Asymmetric Risk/Reward (6.2x Bull/Bear Skew) Backstopped by Conservative DCF Accounting:** Our blended 12-month target of **€1,145.00** (unrounded €1,147.49) combines 35% Perpetuity Growth DCF (€1,028.18 at 9.23% WACC / 3.00% g), 35% Exit Multiple DCF (€1,325.23 at 17.0x FY30E EBITDA), 20% EV/FY27E EBITDA Comps (€1,107.32 at 18.0x), and 10% Forward P/E Comps (€1,023.31 at 24.0x). Crucially, our DCF **excludes €265M–€448M/yr of float interest income** from UFCF — leaving an unmodeled ~€125–€150/sh free option on elevated policy rates. Across our live scenario tree, **Bear Case downside is contained at €787.77 (-10.7%)** vs. **Bull Case upside of €1,474.18 (+67.0%)**.",
    ]
    for tp_b in thesis_pillars:
        add_bullet_para(doc, tp_b, symbol="■")

    figure_counter[0] += 1
    add_chart_figure(
        doc,
        "chart_33_scenario_target_prices.png",
        figure_counter[0],
        "Asymmetric Risk/Reward — Bear (€788) / Base (€1,145) / Bull (€1,474) & Probability-Weighted (€1,123) Targets",
        "Source: Analyst Financial Model (ADYEN_Financial_Model_2026-11-28.xlsx, Valuation Summary tab) [ASSUMPTION] | As of Nov 28, 2026.",
    )

    add_section_h2(doc, "Summary of Key Investment Risks (Balanced Assessment)")
    add_body_para(
        doc,
        "Our BUY rating is balanced against ten material risks examined in detail in Section 2.9. The four highest-impact risks that could push Adyen toward our Bear Case (€788) are: "
        "(1) **North America Digital Price Competition** from Stripe and PayPal/Braintree compressing Digital take rates below 15.0 bps; "
        "(2) **Governance & Margin Discipline Execution** during the simultaneous CEO/CFO transition (Ingo Uytdehaage sole CEO Jan 2027, Niclas Neglén CFO Feb 2027) after dropping the >55% margin target; "
        "(3) **First-Ever M&A Integration Risk** on Talon.One (€750M) and Orb ($335M) introducing €1.04B of goodwill/intangibles and enterprise software sales complexity; and "
        "(4) **Macro & Interest Rate Sensitivity**, as consumer retail slowdowns curb processed volume growth and rapid ECB/Fed rate cuts reduce below-the-line float interest income (~15%–19% of GAAP EBT)."
    )

    # =======================================================================
    # SECTION 2: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOC + CHARTS)
    # =======================================================================
    add_section_h1(doc, "2. Company 101 — Business Model, Competitive Moat & Industry Landscape", page_break=True)

    with open(RESEARCH_MD, "r", encoding="utf-8") as f:
        res_lines = f.readlines()

    # Locate Section 1 start and Section 10 (Data Sources -> goes to Appendix B)
    s1_idx = next(i for i, l in enumerate(res_lines) if l.startswith("## 1. COMPANY OVERVIEW"))
    s10_idx = next(i for i, l in enumerate(res_lines) if l.startswith("## 10. DATA SOURCES"))

    sec2_charts = {
        "Scale, Commercial Pillars": [
            (
                "chart_03_revenue_by_product_stacked_area.png",
                "Net Revenue Mix Shift by Commercial Pillar (FY2022A–FY2030E)",
                "Source: Adyen FY2022–FY2025 Annual Reports, H1 2026 Report, Analyst Model [ASSUMPTION]."
            ),
            (
                "chart_04_revenue_by_geography_stacked_bar.png",
                "Geographic Net Revenue Composition — EMEA, North America, APAC & LatAm (FY2022A–FY2030E)",
                "Source: Adyen FY2022–FY2025 Annual Reports, H1 2026 Report, Analyst Model [ASSUMPTION]."
            ),
        ],
        "Pricing Model & Take-Rate Mechanics": [
            (
                "chart_05_processed_volume_and_take_rate.png",
                "Total Processed Volume (€B) by Pillar & Blended Implied Net Take Rate (bps)",
                "Source: Adyen Annual Reports, Q3 2026 Business Update, Analyst Model [ASSUMPTION]."
            ),
            (
                "chart_06_pillar_take_rate_evolution.png",
                "Implied Net Take Rate Evolution by Commercial Pillar (bps, FY2022A–FY2030E)",
                "Source: Adyen Filings & Analyst Model [ASSUMPTION]."
            ),
        ],
        "Bottom-Up & Top-Down TAM Sizing": [
            (
                "chart_14_global_payments_tam_and_share.png",
                "Global Enterprise Payments Addressable Volume SAM (€34T) & Embedded Finance TAM (~€127B)",
                "Source: Adyen Investor Day 2025, BCG/McKinsey Global Payments Reports, Analyst Estimates [ASSUMPTION]."
            ),
        ],
    }

    render_md_section(
        doc, res_lines, s1_idx, s10_idx,
        heading_offset=0,
        inline_charts=sec2_charts,
        figure_counter=figure_counter,
    )

    # =======================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PAYMENTS-BANK ACCOUNTING & PROJECTIONS
    # =======================================================================
    add_section_h1(doc, "3. Financial Analysis, Payments-Bank Accounting & Projections", page_break=True)

    add_section_h2(doc, "3.1 Historical Performance & Q3 2026 Momentum")
    add_body_para(
        doc,
        "Between **FY2022A and FY2025A**, Adyen compounded Net Revenue at a **21.1% CAGR** from **€1,330.2M to €2,364.2M**, "
        "while scaling Processed Volume from **€767.5B to €1,394.3B**. Following a deliberate 2023 investment trough (when accelerated engineering hiring "
        "temporarily compressed IFRS EBITDA margin from **54.8% in FY22A to 45.7% in FY23A**), Adyen demonstrated powerful operating leverage across 2024–2025, "
        "expanding EBITDA margin back to **49.9% in FY24A** and **52.7% in FY25A** (€1,245.7M EBITDA) with **86.1% EBITDA-to-FCF conversion**."
    )
    add_body_para(
        doc,
        "In **H1 2026A** (Interim Condensed Consolidated Financial Statements, Aug 13, 2026), Net Revenue grew **+20.1% YoY (+21% CC)** to **€1,313.1M**, "
        "IFRS EBITDA rose **+18.4% YoY** to **€644.1M (49.1% margin)**, and Net Income reached **€512.0M (€16.19 diluted EPS)**. "
        "Momentum accelerated further in the **Q3 2026 Business Update** (Oct 28, 2026): Net Revenue climbed **+23% YoY (+22% CC)** to **€738.1M** "
        "on **€451.1B (+30% YoY)** processed volume, including initial quarterly contributions from Talon.One and Orb (closed July 1, 2026; adding 399 FTEs to 5,596 total FTEs). "
        "Management reaffirmed FY2026E Net Revenue growth of **21%–23% CC** while resetting FY2026E EBITDA margin to **50%** and CapEx to **7%** of net revenue."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_02_net_revenue_and_growth.png", figure_counter[0],
        "Adyen N.V. — Consolidated Net Revenue (€M) & YoY Growth Trajectory (FY2022A–FY2030E)",
        "Source: Adyen FY2022–FY2025 Annual Reports, H1 2026 Interim Report, Analyst Model [ASSUMPTION]."
    )

    add_section_h2(doc, "3.2 Critical Payments-Bank Accounting Framework")
    add_callout_box(
        doc,
        "CRITICAL ACCOUNTING DISCIPLINE — FOUR PAYMENTS-BANK DISTINCTIONS",
        "1. Net Revenue vs. Gross Revenue: Effective FY2024 under IFRS 15 agent presentation, interchange and scheme fees are netted from processing revenue (explaining the optical gross revenue step-down from €8.94B in FY22A to €2.65B in FY25A). Net Revenue is the sole apples-to-apples economic top-line KPI.\n"
        "2. Own Corporate Cash vs. Pass-Through Merchant Float: As a regulated Dutch bank (DNB/ECB), Adyen's €12,392.8M total IFRS cash (June 30, 2026) includes €7,494.6M of net pass-through merchant settlement funds (€8,097.4M merchant payables less €602.8M settlement receivables) and €330.9M restricted regulatory cash. Subtracting remaining July 1, 2026 M&A cash (€300.9M) yields €4,266.4M of Adyen's own unrestricted corporate cash.\n"
        "3. Float Interest Income Conservatism: Adyen earns substantial interest on central-bank merchant balances (€267.6M in FY25A; €264.5M modeled in FY26E), reported below EBIT in Finance Income. We model float interest explicitly on the Income Statement for EPS accuracy but strictly EXCLUDE it from DCF Unlevered FCF.\n"
        "4. Real Economic SBC Expense: Unlike U.S. peers using Adjusted EBITDA, Adyen expenses IFRS equity-settled SBC (€40.6M in FY25A; €74.5M or 2.6% of net revenue in FY26E) directly inside EBIT, EBITDA, and UFCF."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_11_payments_bank_cash_decomposition.png", figure_counter[0],
        "Payments-Bank Balance Sheet — Adyen Own Unrestricted Cash vs. Restricted Cash & Merchant Float",
        "Source: Adyen FY2022–FY2025 Annual Reports, H1 2026 Interim Report (Note 9), Analyst Model [ASSUMPTION]."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_12_float_interest_income_vs_ebit.png", figure_counter[0],
        "Core Operating EBIT vs. Below-the-Line Float & Own-Cash Finance Income (FY2022A–FY2030E)",
        "Source: Adyen EU-IFRS Financial Statements & Analyst Model [ASSUMPTION]."
    )

    add_section_h2(doc, "3.3 Projection Assumptions (FY2026E–FY2030E Base Case) [ASSUMPTION]")
    add_body_para(
        doc,
        "Our 5-year Base Case model projects Net Revenue compounding at an **18.0% CAGR** from **€2,364.2M (FY25A)** to **€5,396.2M (FY30E)**, "
        "IFRS EBITDA growing at a **19.0% CAGR** to **€2,967.9M (55.0% margin)**, and Diluted EPS rising at a **16.5% CAGR** from **€33.61 to €72.27**:"
    )
    assump_bullets = [
        "**Commercial Pillar Volume & Take-Rate Drivers:** Digital processed volume grows 21% in FY26E moderating to 11.5% by FY30E with gradual enterprise tiering yield compression (`16.90 bps -> 15.80 bps`); Unified Commerce grows 24% -> 16% with Talon.One loyalty attach expanding yield (`17.75 bps -> 18.10 bps`); Platforms compounds 44% -> 22% as embedded finance matures (`12.25 bps -> 12.00 bps`).",
        "**Operating Leverage & Cost Discipline:** Employee benefits ex-SBC peak at **30.6% of net revenue in FY26E** (absorbing Talon.One/Orb and U.S. sales expansion) before leveraging to **28.3% by FY30E**. SBC scales conservatively from **1.7% (FY25A) to 3.0% (FY27E–FY30E)** to reflect Orb/U.S. RSU grants. Other Operating Expenses leverage from **16.8% to 13.7%**, lifting IFRS EBITDA margin from **50.0% (FY26E)** back to **55.0% (FY30E)**.",
        "**CapEx & Free Cash Flow Conversion:** CapEx spikes temporarily to **7.0% of net revenue (€200.6M) in FY26E** per management's Q3 pull-forward guidance, then normalizes to **5.3% (FY27E) -> 4.8% (FY30E)**, restoring EBITDA-to-Management FCF conversion to **86.5%–88.5%**.",
        "**Tax Rate & Balance Sheet:** Effective tax rate modeled at **24.2%** (Dutch statutory 25.8% partially offset by Dutch Innovation Box R&D benefits); zero new financial debt assumed; annual corporate cash builds to **€12.67B by FY30E** absent capital return (representing substantial unmodeled buyback optionality).",
    ]
    for ab in assump_bullets:
        add_bullet_para(doc, ab)

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_07_ebitda_ebit_margin_trajectory.png", figure_counter[0],
        "IFRS EBITDA (€M) & Operating Margin Recovery (FY2022A–FY2030E)",
        "Source: Adyen Annual/H1 Reports & Analyst Model [ASSUMPTION]."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_08_opex_and_sbc_intensity.png", figure_counter[0],
        "Operating Expense Structure & Disciplined SBC Intensity (% of Net Revenue)",
        "Source: Adyen EU-IFRS Filings & Analyst Model [ASSUMPTION]."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_09_fcf_and_conversion.png", figure_counter[0],
        "Management Free Cash Flow, DCF Unlevered FCF & EBITDA-to-FCF Conversion (%)",
        "Source: Adyen EU-IFRS Filings & Analyst Model [ASSUMPTION]."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_10_capex_and_intensity.png", figure_counter[0],
        "Capital Expenditures (€M) & CapEx Intensity (% Net Revenue — FY26E Data-Center Pull-Forward)",
        "Source: Adyen Filings, Q3 2026 Business Update & Analyst Model [ASSUMPTION]."
    )

    # ---- EXTRACTED FINANCIAL STATEMENT TABLES (FY22A–FY30E) ----
    add_section_h2(doc, "3.4 Integrated Three-Statement Financial Model Summary")

    cols_8 = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY22A..FY30E (9 cols)
    sh_yrs = [ws_rev.cell(4, c).value.replace("FY20", "'") for c in cols_8]
    cw_9 = [2.05] + [0.55] * 9

    # Table 2: Revenue Model
    rev_rows = [
        ["Digital Volume (€B)"] + [fmt_eur_0(ws_rev.cell(7, c).value) for c in cols_8],
        ["Unified Commerce Vol (€B)"] + [fmt_eur_0(ws_rev.cell(8, c).value) for c in cols_8],
        ["Platforms Volume (€B)"] + [fmt_eur_0(ws_rev.cell(9, c).value) for c in cols_8],
        ["Total Processed Volume (€B)"] + [fmt_eur_0(ws_rev.cell(11, c).value) for c in cols_8],
        ["Digital Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(18, c).value) for c in cols_8],
        ["Unified Comm. Net Rev (€M)"] + [fmt_eur_0(ws_rev.cell(19, c).value) for c in cols_8],
        ["Platforms Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(20, c).value) for c in cols_8],
        ["Total Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(21, c).value) for c in cols_8],
        ["  YoY Net Revenue Growth"] + [fmt_pct(ws_rev.cell(22, c).value) for c in cols_8],
        ["Blended Take Rate (bps)"] + [fmt_bps(ws_rev.cell(23, c).value) for c in cols_8],
        ["EMEA Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(32, c).value) for c in cols_8],
        ["North America Net Rev (€M)"] + [fmt_eur_0(ws_rev.cell(33, c).value) for c in cols_8],
        ["APAC Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(34, c).value) for c in cols_8],
        ["LatAm Net Revenue (€M)"] + [fmt_eur_0(ws_rev.cell(35, c).value) for c in cols_8],
    ]
    add_styled_table(
        doc, ["Revenue Model (€M / €B)"] + sh_yrs, rev_rows,
        col_widths=cw_9, right_align_from=1, bold_rows=[3, 8, 9], highlight_rows=[7], font_size=7.1,
        title="Table 2: Revenue Model — Processed Volume, Pillar Net Revenue & Geographic Mix (FY2022A–FY2030E)",
        source_note="Source: Adyen Annual Reports & Analyst Model (Revenue Model tab; Geographic Recon Check = 0.0 every period) [ASSUMPTION]."
    )

    # Table 3: Income Statement
    is_rows = [
        ["Non-Interest Revenue (IFRS)"] + [fmt_eur_0(ws_is.cell(7, c).value) for c in cols_8],
        ["Costs from Fin. Inst. & COGS"] + [fmt_eur_0(ws_is.cell(8, c).value) for c in cols_8],
        ["Operational Net Interest Inc."] + [fmt_eur_0(ws_is.cell(10, c).value) for c in cols_8],
        ["NET REVENUE"] + [fmt_eur_0(ws_is.cell(12, c).value) for c in cols_8],
        ["Employee Benefits (ex-SBC)"] + [fmt_eur_0(ws_is.cell(16, c).value) for c in cols_8],
        ["Stock-Based Compensation"] + [fmt_eur_0(ws_is.cell(17, c).value) for c in cols_8],
        ["Other Operating Expenses"] + [fmt_eur_0(ws_is.cell(19, c).value) for c in cols_8],
        ["Depreciation & Amortization"] + [fmt_eur_0(ws_is.cell(20, c).value) for c in cols_8],
        ["Operating Income (EBIT)"] + [fmt_eur_0(ws_is.cell(22, c).value) for c in cols_8],
        ["  EBIT Margin (% Net Rev)"] + [fmt_pct(ws_is.cell(23, c).value) for c in cols_8],
        ["IFRS EBITDA (EBIT + D&A)"] + [fmt_eur_0(ws_is.cell(24, c).value) for c in cols_8],
        ["  EBITDA Margin (% Net Rev)"] + [fmt_pct(ws_is.cell(25, c).value) for c in cols_8],
        ["Net Finance Inc. (Float Int.)"] + [fmt_eur_0(ws_is.cell(30, c).value) for c in cols_8],
        ["Income Before Taxes (EBT)"] + [fmt_eur_0(ws_is.cell(31, c).value) for c in cols_8],
        ["Income Tax Expense"] + [fmt_eur_0(ws_is.cell(32, c).value) for c in cols_8],
        ["NET INCOME"] + [fmt_eur_0(ws_is.cell(33, c).value) for c in cols_8],
        ["Diluted Shares (Millions)"] + [f"{float(ws_is.cell(37, c).value):.2f}" for c in cols_8],
        ["Diluted EPS (EUR)"] + [fmt_eps(ws_is.cell(38, c).value) for c in cols_8],
    ]
    add_styled_table(
        doc, ["Income Statement (€M, IFRS)"] + sh_yrs, is_rows,
        col_widths=cw_9, right_align_from=1, bold_rows=[8, 9, 11, 13, 17], highlight_rows=[3, 10, 15], font_size=7.1,
        title="Table 3: Consolidated Income Statement (FY2022A–FY2030E, Base Case)",
        source_note="Source: Adyen Annual Reports (EU-IFRS) & Analyst Model (Income Statement tab; SBC strictly expensed) [ASSUMPTION]."
    )

    # Table 4: Cash Flow Statement
    cf_rows = [
        ["Net Income"] + [fmt_eur_0(ws_cf.cell(7, c).value) for c in cols_8],
        ["D&A + Non-Cash SBC"] + [fmt_eur_0(float(ws_cf.cell(8, c).value) + float(ws_cf.cell(9, c).value)) for c in cols_8],
        ["Change in Corp. Op. NWC"] + [fmt_eur_0(ws_cf.cell(10, c).value) for c in cols_8],
        ["Change in Merchant Float"] + [fmt_eur_0(ws_cf.cell(11, c).value) for c in cols_8],
        ["IFRS Operating Cash Flow"] + [fmt_eur_0(ws_cf.cell(13, c).value) for c in cols_8],
        ["  Corp. OCF (Excl. Float)"] + [fmt_eur_0(ws_cf.cell(14, c).value) for c in cols_8],
        ["Capital Expenditures"] + [fmt_eur_0(ws_cf.cell(18, c).value) for c in cols_8],
        ["Acquisitions (Talon.One/Orb)"] + [fmt_eur_0(ws_cf.cell(19, c).value) for c in cols_8],
        ["Investing Cash Flow (CFI)"] + [fmt_eur_0(ws_cf.cell(21, c).value) for c in cols_8],
        ["Financing Cash Flow (CFF)"] + [fmt_eur_0(ws_cf.cell(26, c).value) for c in cols_8],
        ["Ending Total Cash (IFRS)"] + [fmt_eur_0(ws_cf.cell(31, c).value) for c in cols_8],
        ["Management FCF (€M)"] + [fmt_eur_0(ws_cf.cell(32, c).value) for c in cols_8],
        ["  Mgmt FCF / EBITDA Conv."] + [fmt_pct(ws_cf.cell(33, c).value) for c in cols_8],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement (€M)"] + sh_yrs, cf_rows,
        col_widths=cw_9, right_align_from=1, bold_rows=[5, 8, 10, 12], highlight_rows=[4, 11], font_size=7.1,
        title="Table 4: Consolidated Cash Flow Statement & Management FCF Reconciliation (FY2022A–FY2030E)",
        source_note="Source: Adyen Annual Reports & Analyst Model (Cash Flow Statement tab; Ending Cash ties to Balance Sheet) [ASSUMPTION]."
    )

    # Table 5: Balance Sheet
    bs_rows = [
        ["Own Corporate Cash (Unrestr.)"] + [fmt_eur_0(ws_bs.cell(7, c).value) for c in cols_8],
        ["Restricted Regulatory Cash"] + [fmt_eur_0(ws_bs.cell(8, c).value) for c in cols_8],
        ["Merchant Settlement Cash"] + [fmt_eur_0(ws_bs.cell(9, c).value) for c in cols_8],
        ["Total Cash & Equiv. (IFRS)"] + [fmt_eur_0(ws_bs.cell(11, c).value) for c in cols_8],
        ["Merchant & Op. Rec. / Inv."] + [fmt_eur_0(float(ws_bs.cell(12, c).value)+float(ws_bs.cell(13, c).value)+float(ws_bs.cell(14, c).value)) for c in cols_8],
        ["Total Current Assets"] + [fmt_eur_0(ws_bs.cell(16, c).value) for c in cols_8],
        ["PP&E + ROU Assets"] + [fmt_eur_0(float(ws_bs.cell(17, c).value)+float(ws_bs.cell(18, c).value)) for c in cols_8],
        ["Goodwill & Intangibles (M&A)"] + [fmt_eur_0(ws_bs.cell(19, c).value) for c in cols_8],
        ["TOTAL ASSETS"] + [fmt_eur_0(ws_bs.cell(22, c).value) for c in cols_8],
        ["Payables to Merchants (Float)"] + [fmt_eur_0(ws_bs.cell(25, c).value) for c in cols_8],
        ["Op. Payables & Leases (IFRS16)"] + [fmt_eur_0(float(ws_bs.cell(26, c).value)+float(ws_bs.cell(27, c).value)+float(ws_bs.cell(32, c).value)) for c in cols_8],
        ["Financial Debt (Bonds/Loans)"] + [fmt_eur_0(ws_bs.cell(30, c).value) for c in cols_8],
        ["TOTAL LIABILITIES"] + [fmt_eur_0(ws_bs.cell(34, c).value) for c in cols_8],
        ["TOTAL EQUITY"] + [fmt_eur_0(ws_bs.cell(40, c).value) for c in cols_8],
        ["Balance Check (Assets-L&E)"] + [f"{float(ws_bs.cell(42, c).value):.2f}" for c in cols_8],
    ]
    add_styled_table(
        doc, ["Balance Sheet (€M, IFRS)"] + sh_yrs, bs_rows,
        col_widths=cw_9, right_align_from=1, bold_rows=[0, 3, 5, 11, 12, 14], highlight_rows=[8, 13], font_size=7.1,
        title="Table 5: Consolidated Balance Sheet — Separating Corporate Own Cash from Merchant Float (FY2022A–FY2030E)",
        source_note="Source: Adyen Annual Reports & Analyst Model (Balance Sheet tab; Balance Check = 0.00 across all 10 periods incl. H1 26A)."
    )

    add_section_h2(doc, "3.5 Bear, Base & Bull Scenario Analysis [ASSUMPTION]")
    add_body_para(
        doc,
        "Our live `Scenarios` tab toggles all three commercial pillars, cost ratios, CapEx intensity, float yields, and terminal valuation parameters "
        "via a single `Case` selector (`1=Bear`, `2=Base`, `3=Bull`). In the **Bear Case** (25% probability; €788 target, -10.7%), aggressive U.S. pricing pressure "
        "slows Net Revenue to an **11.0% 5Y CAGR** (€3.99B in FY30E) with EBITDA margin stuck at **48.5%**. In the **Bull Case** (20% probability; €1,474 target, +67.0%), "
        "Talon.One/Orb cross-sell and Platforms acceleration lift Net Revenue to a **22.8% 5Y CAGR** (€6.61B in FY30E) and **57.0% EBITDA margin**."
    )

    figure_counter[0] += 1
    add_chart_figure(
        doc, "chart_13_bear_base_bull_revenue_ebitda.png", figure_counter[0],
        "Bear, Base & Bull Scenario Trajectories — Net Revenue & IFRS EBITDA (FY2026E–FY2030E)",
        "Source: Analyst Model (Scenarios tab; live single-selector scenario architecture) [ASSUMPTION]."
    )

    # =======================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 VALUATION DOC + CHARTS)
    # =======================================================================
    add_section_h1(doc, "4. Valuation Analysis, Sensitivities & Catalysts", page_break=True)

    with open(VALUATION_MD, "r", encoding="utf-8") as f:
        val_lines = f.readlines()

    v1_idx = next(i for i, l in enumerate(val_lines) if l.startswith("## 1. EXECUTIVE VALUATION SUMMARY"))

    sec4_charts = {
        "Multi-Methodology Valuation Reconciliation": [
            (
                "chart_32_valuation_football_field.png",
                "Multi-Methodology Valuation Football Field vs. Current Price (€882.60) & 12M Target (€1,145.00)",
                "Source: Analyst Financial Model (Valuation Summary tab) & Yahoo Finance (Nov 27, 2026) [ASSUMPTION]."
            ),
        ],
        "Terminal Value, Discounting Discipline": [
            (
                "chart_17_dcf_value_bridge_waterfall.png",
                "DCF Enterprise-to-Equity Value Bridge Waterfall (Perpetuity Growth Base Case)",
                "Source: Analyst Model (DCF tab; strictly adds €4.27B Adyen own unrestricted cash & excludes €7.49B merchant float)."
            ),
        ],
        "Table A: Perpetuity Growth DCF": [
            (
                "chart_28_dcf_sensitivity_heatmap.png",
                "5×5 DCF Sensitivity Heatmap — Perpetuity Growth Method (WACC × Terminal Growth g)",
                "Source: Analyst Model (DCF!C74:G78 live SUMPRODUCT matrix; base cell = €1,028.18) [ASSUMPTION]."
            ),
        ],
        "Table B: Exit Multiple DCF": [
            (
                "chart_29_dcf_exit_multiple_heatmap.png",
                "5×5 DCF Sensitivity Heatmap — Exit Multiple Method (WACC × Exit EV/FY30E EBITDA)",
                "Source: Analyst Model (DCF!C83:G87 live SUMPRODUCT matrix; strict EOY discounting; base cell = €1,325.23) [ASSUMPTION]."
            ),
        ],
        "COMPARABLE COMPANY ANALYSIS": [
            (
                "chart_15_peer_rule_of_x_benchmarking.png",
                "Global Payments Peer Benchmarking — YoY Growth vs. EBITDA Margin (Rule of X Bubble Chart)",
                "Source: Yahoo Finance (Nov 27, 2026), Company Filings & Analyst Model (Adyen FY26E / True EV)."
            ),
            (
                "chart_16_peer_valuation_multiples.png",
                "Comparable Company Valuation Multiples — EV/EBITDA & Forward P/E vs. Peer Medians",
                "Source: Yahoo Finance (Nov 27, 2026), Company Filings & Analyst Model (EUR FX 1.0939)."
            ),
        ],
    }

    render_md_section(
        doc, val_lines, v1_idx, len(val_lines),
        heading_offset=0,
        inline_charts=sec4_charts,
        figure_counter=figure_counter,
    )

    # =======================================================================
    # APPENDIX A: EXTENDED OPERATING KPIs & VALUATION RATIOS
    # =======================================================================
    add_section_h1(doc, "Appendix A: Extended Operating KPIs & Valuation Ratios", page_break=True)

    kpi_rows = [
        ["Digital % of Net Revenue"] + [fmt_pct(ws_rev.cell(24, c).value) for c in cols_8],
        ["Unified Commerce % Net Rev"] + [fmt_pct(ws_rev.cell(25, c).value) for c in cols_8],
        ["Platforms % of Net Revenue"] + [fmt_pct(ws_rev.cell(26, c).value) for c in cols_8],
        ["EMEA % of Net Revenue"] + [fmt_pct(float(ws_rev.cell(32, c).value)/float(ws_rev.cell(21, c).value)) for c in cols_8],
        ["North America % of Net Rev"] + [fmt_pct(float(ws_rev.cell(33, c).value)/float(ws_rev.cell(21, c).value)) for c in cols_8],
        ["Employee Benefits ex-SBC %"] + [fmt_pct(float(ws_is.cell(16, c).value)/float(ws_is.cell(12, c).value)) for c in cols_8],
        ["SBC % of Net Revenue"] + [fmt_pct(float(ws_is.cell(17, c).value)/float(ws_is.cell(12, c).value)) for c in cols_8],
        ["Other OpEx % of Net Revenue"] + [fmt_pct(float(ws_is.cell(19, c).value)/float(ws_is.cell(12, c).value)) for c in cols_8],
        ["D&A % of Net Revenue"] + [fmt_pct(float(ws_is.cell(20, c).value)/float(ws_is.cell(12, c).value)) for c in cols_8],
        ["CapEx % of Net Revenue"] + [fmt_pct(abs(float(ws_cf.cell(18, c).value))/float(ws_is.cell(12, c).value)) for c in cols_8],
        ["Effective Tax Rate (%)"] + [fmt_pct(ws_is.cell(35, c).value) for c in cols_8],
        ["Rule of X (Rev Gr + EBITDA%)"] + [f"{(float(ws_is.cell(13, c).value)+float(ws_is.cell(25, c).value))*100:.1f}" for c in cols_8],
        ["True EV / Net Revenue (Spot)"] + [fmt_x(true_ev / float(ws_is.cell(12, c).value)) for c in cols_8],
        ["True EV / EBITDA (Spot)"] + [fmt_x(true_ev / float(ws_is.cell(24, c).value)) for c in cols_8],
        ["P / E (Diluted, Spot €882.60)"] + [fmt_x(curr_px / float(ws_is.cell(38, c).value)) for c in cols_8],
        ["Mgmt FCF Yield (% Mkt Cap)"] + [fmt_pct(float(ws_cf.cell(32, c).value)/mkt_cap) for c in cols_8],
    ]
    add_styled_table(
        doc, ["Key Ratio / Valuation Metric"] + sh_yrs, kpi_rows,
        col_widths=cw_9, right_align_from=1, bold_rows=[6, 9, 11], highlight_rows=[13, 14, 15], font_size=7.1,
        title="Table A1: Extended Operating Margins, Mix Ratios & Implied Multiples (FY2022A–FY2030E)",
        source_note="Source: ADYEN_Financial_Model_2026-11-28.xlsx (recalculated cached outputs) | Spot Price €882.60, True EV €24.18B."
    )

    # Model QA Audit Summary Box
    qa_rows = [
        ["Workbook File", "research/companies/ADYEN.AS/models/ADYEN_Financial_Model_2026-11-28.xlsx (9 Tabs)"],
        ["LibreOffice Recalculation (recalc_xlsx.py)", "PASS (Exit 0) — 1,339 live formulas, 0 formula errors, 0 uncached formulas, 0 Data Tables"],
        ["Institutional DCF Audit (validate_dcf.py)", "PASS (Exit 0) — 0 errors; 1 expected 5Y high-growth TV diagnostic warning (79.9% of EV, disclosed)"],
        ["Balance Sheet & Geo Recon Integrity", "All 10 Balance Checks = 0.00; All 10 Geographic Revenue Checks = 0.00"],
        ["Sensitivity Matrix Tie-Out", "DCF!E76 == DCF!C58 (€1,028.18) and DCF!E85 == DCF!C70 (€1,325.23) to 6 decimal places"],
    ]
    add_styled_table(
        doc, ["Quality Assurance Verification Gate", "Verified Result"], qa_rows,
        col_widths=[2.5, 4.5], right_align_from=99, bold_rows=[1, 2], font_size=8.2,
        title="Table A2: Automated Financial Model Quality Assurance Sign-Off"
    )

    # =======================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (WITH CLICKABLE HYPERLINKS)
    # =======================================================================
    add_section_h1(doc, "Appendix B: Data Sources & References", page_break=True)
    render_md_section(
        doc, res_lines, s10_idx + 1, len(res_lines),
        heading_offset=0, inline_charts={}, figure_counter=figure_counter
    )

    # =======================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =======================================================================
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers", page_break=True)

    add_callout_box(
        doc,
        "IMPORTANT NOTICE — DRAFT RESEARCH DOCUMENT (NOT INVESTMENT ADVICE)",
        "This document is a DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. It has been prepared strictly as an internal institutional equity research draft for human analyst review, validation, and supervisory approval. Nothing contained herein constitutes, or should be construed as, personalized investment advice, a solicitation, or an offer to buy or sell any security or financial instrument. Do not distribute externally or rely upon this draft for trading decisions prior to full human analyst verification and compliance sign-off.",
        fill_hex=HEX_DRAFT_BG, border_hex=HEX_DRAFT_TXT
    )

    disc_items = [
        "**Methodology & Tagging Conventions:** Historical financial figures are extracted directly from Adyen N.V.'s published EU-IFRS Annual Reports, H1 2026 Interim Condensed Consolidated Financial Statements (published August 13, 2026), and Q3 2026 Business Update (published October 28, 2026), alongside live Euronext Amsterdam market data as of November 27, 2026 (`yfinance`). Forward estimates, growth curves, margin trajectories, WACC inputs, and peer target multiples are explicitly labeled `[ASSUMPTION]`. Any unverified data points are labeled `[UNSOURCED]`.",
        "**IFRS & Non-GAAP / Payments-Bank Accounting Disclosure:** Adyen reports under International Financial Reporting Standards as adopted by the European Union (EU-IFRS) in Euros (EUR). Throughout this report, Net Revenue (IFRS Non-Interest Revenue less Costs from Financial Institutions and COGS plus Operational Net Interest Income) is presented as the primary economic top-line metric with explicit reconciliation to IFRS Gross Revenue. Pass-through merchant settlement funds (€7,494.6M net as of June 30, 2026) and restricted cash (€330.9M) are excluded from Enterprise Value calculations. Stock-Based Compensation is treated strictly as a real economic expense in EBIT, EBITDA, and Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Our standardized 12-month investment rating framework is defined objectively by implied total return (price appreciation plus dividend yield) relative to current market price: **BUY** = implied return >= +15.0%; **HOLD** = implied return between -10.0% and +15.0%; **SELL** = implied return <= -10.0%. Ratings and price targets are subject to change without notice based on quarterly earnings, macro rate movements, or thesis-break triggers.",
        "**Analyst Independence & Conflicts Disclosure:** `[CONFLICTS & OWNERSHIP DISCLOSURE — TO BE COMPLETED BY REVIEWING RESEARCH ANALYST / COMPLIANCE DEPARTMENT PRIOR TO ANY DISTRIBUTION]`. No analyst credentials, firm affiliations, or personal holdings are asserted in this draft.",
    ]
    for di in disc_items:
        add_bullet_para(doc, di, symbol="■", font_size=8.8)

    # Review Sign-Off Table
    signoff_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Status: DRAFT — PENDING HUMAN REVIEW"],
        ["Supervisory Analyst / Director of Research", "[SUPERVISORY REVIEW — PENDING]", "Compliance Sign-Off: PENDING"],
        ["Report Date & Market Data Anchor", "November 28, 2026 (Close: Nov 27, 2026)", "Euronext Amsterdam: ADYEN.AS (€882.60)"],
        ["Primary Financial Model Linked", "ADYEN_Financial_Model_2026-11-28.xlsx", "recalc_xlsx PASS | validate_dcf PASS"],
    ]
    add_styled_table(
        doc, ["Review Role / Control", "Assignment / Reference", "Approval Status"], signoff_rows,
        col_widths=[2.3, 2.5, 2.2], right_align_from=99, bold_rows=[0, 1], font_size=8.4,
        title="Internal Analyst Review & Compliance Sign-Off Block"
    )

    doc.save(OUT_DOCX)
    print(f"SAVED REPORT DOCX: {OUT_DOCX}")
    print(f"Total Embedded Figures: {figure_counter[0]}")
    print(f"Total Paragraphs: {len(doc.paragraphs)} | Total Tables: {len(doc.tables)}")


if __name__ == "__main__":
    build_report()
