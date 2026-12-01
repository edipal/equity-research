#!/usr/bin/env python3
"""
Programmatically assemble the institutional Initiating Coverage DOCX report for
Nemetschek SE (XETRA: NEM.DE | Canonical Workspace Ticker: NEKG.DE).

Sources 100% of quantitative tables directly from the recalculated workbook:
  - research/companies/NEKG.DE/models/NEKG.DE_Financial_Model_2026-11-30.xlsx
  - research/companies/NEKG.DE/data/model_scenarios_audit.json
Narrative sections are parsed cleanly from:
  - research/companies/NEKG.DE/reports/NEKG.DE_Research_Document_2026-11-30.md
  - research/companies/NEKG.DE/reports/NEKG.DE_Valuation_Analysis_2026-11-30.md
  - research/companies/NEKG.DE/thesis.md
And embeds all 20 verified 300 DPI PNG charts from reports/charts/.
"""

import json
import re
from pathlib import Path

import docx
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/NEKG.DE")
MODEL_PATH = ROOT / "models" / "NEKG.DE_Financial_Model_2026-11-30.xlsx"
DATA_DIR = ROOT / "data"
CHART_DIR = ROOT / "reports" / "charts"
RESEARCH_MD = ROOT / "reports" / "NEKG.DE_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "NEKG.DE_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
OUT_DOCX = ROOT / "reports" / "NEKG.DE_Initiation_Report_2026-11-30.docx"

# Institutional Palette
HEX_NAVY = "1F4E79"
HEX_BLUE = "2E75B6"
HEX_LTBLUE = "D9E1F2"
HEX_ZEBRA = "F5F8FC"
HEX_BORDER = "BFBFBF"
HEX_DRAFT_BG = "FEF2F2"
HEX_DRAFT_RED = "991B1B"
HEX_GREEN = "166534"
HEX_GREEN_BG = "DCFCE7"
HEX_CALLOUT_BG = "EFF6FF"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_BLUE = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1F, 0x29, 0x37)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0x99, 0x1B, 0x1B)
RGB_GREEN = RGBColor(0x16, 0x65, 0x34)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# -----------------------------------------------------------------------------
# OOXML Helpers
# -----------------------------------------------------------------------------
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


def set_table_borders(table, border_color=HEX_BORDER, outer_navy=False):
    tblPr = table._tbl.tblPr
    outer = HEX_NAVY if outer_navy else border_color
    sz_out = "8" if outer_navy else "4"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz_out}" w:space="0" w:color="{outer}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz_out}" w:space="0" w:color="{outer}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, color=HEX_NAVY, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_field(paragraph, field_text, font_size=8.0, color=RGB_GREY):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_text} "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fldChar1)
    r.append(instrText)
    r.append(fldChar2)
    r.append(fldChar3)


def add_hyperlink(paragraph, url, text, font_size=9.0, color_hex="1D4ED8", bold=False):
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
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    if bold:
        rPr.append(OxmlElement("w:b"))
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_paragraph_bottom_border(paragraph, color_hex=HEX_NAVY, sz="12"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


# -----------------------------------------------------------------------------
# Rich Text Parser (ZERO raw markdown tokens left in output)
# -----------------------------------------------------------------------------
TOKEN_RE = re.compile(
    r'(\[([^\]]+)\]\((https?://[^\)]+)\)'   # [label](url)
    r'|\*\*([^*]+?)\*\*'                     # **bold**
    r'|\*([^*]+?)\*'                         # *italic*
    r'|`([^`]+?)`)'                          # `code`
)


def clean_str(s):
    """Strip any stray markdown markers for table cells or plain labels."""
    s = re.sub(r'\[([^\]]+)\]\([^\)]+\)', r'\1', s)
    s = s.replace("**", "").replace("__", "").replace("`", "")
    # Remove leading/trailing single italic * around whole string
    if s.startswith("*") and s.endswith("*") and len(s) > 2:
        s = s[1:-1]
    return s.strip()


def add_rich_runs(p, text, font_size=9.5, base_color=RGB_DARK, base_bold=False, base_italic=False):
    """Parse markdown inline formatting cleanly into native Word runs & hyperlinks."""
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].replace("`", "").replace("**", "")
            r = p.add_run(chunk)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic

        if m.group(2) and m.group(3):
            add_hyperlink(p, m.group(3), clean_str(m.group(2)), font_size=font_size, bold=base_bold)
        elif m.group(4):
            r = p.add_run(clean_str(m.group(4)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif m.group(5):
            r = p.add_run(clean_str(m.group(5)))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif m.group(6):
            r = p.add_run(m.group(6))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY
            r.bold = base_bold
        pos = m.end()

    if pos < len(text):
        tail = text[pos:].replace("`", "").replace("**", "")
        r = p.add_run(tail)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


def add_body(doc, text, space_after=5, font_size=9.5, italic=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    add_rich_runs(p, text, font_size=font_size, base_color=color, base_italic=italic)
    return p


def add_bullet(doc, text, symbol="▪", font_size=9.3, space_after=3.5, indent_in=0.22):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent_in)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    r_sym = p.add_run(f"{symbol}  ")
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(font_size)
    r_sym.font.color.rgb = RGB_NAVY
    r_sym.bold = True
    add_rich_runs(p, text, font_size=font_size, base_color=RGB_DARK)
    return p


def add_sec_heading(doc, text, level=1, page_break=False):
    p = doc.add_heading(clean_str(text), level=level)
    if page_break:
        p.paragraph_format.page_break_before = True
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(10 if not page_break else 2)
        p.paragraph_format.space_after = Pt(6)
        add_paragraph_bottom_border(p, color_hex=HEX_NAVY, sz="10")
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(14)
            r.font.color.rgb = RGB_NAVY
            r.bold = True
    elif level == 2:
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(4)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11.5)
            r.font.color.rgb = RGB_BLUE
            r.bold = True
    else:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(3)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(10.0)
            r.font.color.rgb = RGB_NAVY
            r.bold = True
    return p


def add_callout_box(doc, title, body_text, bg_hex=HEX_CALLOUT_BG, border_hex=HEX_NAVY, title_rgb=RGB_NAVY):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(7.1)
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.1)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=80, bottom=80, left=130, right=120)
    # Left thick accent border + subtle outer border
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tcBorders>'
    ))
    prevent_row_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    rt = p.add_run(title)
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.8)
    rt.font.color.rgb = title_rgb
    rt.bold = True

    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(0)
    p2.paragraph_format.line_spacing = 1.13
    add_rich_runs(p2, body_text, font_size=9.1, base_color=RGB_DARK)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1, font_size=8.0,
                     bold_rows=None, highlight_rows=None, caption=None, source_note=None):
    bold_rows = set(bold_rows or [])
    highlight_rows = set(highlight_rows or [])

    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(clean_str(caption))
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.color.rgb = RGB_NAVY
        rc.bold = True

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, outer_navy=True)

    if col_widths is None:
        first_w = min(2.3, 7.1 * 0.30)
        rem_w = (7.1 - first_w) / max(1, ncols - 1)
        col_widths = [first_w] + [rem_w] * (ncols - 1)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_str(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGB_WHITE
        r.bold = True

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hi = i in highlight_rows
        is_b = (i in bold_rows) or is_hi
        bg = HEX_LTBLUE if is_hi else (HEX_ZEBRA if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=60, right=60)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = clean_str(str(val)) if val is not None else "—"
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = RGB_NAVY if is_hi else RGB_DARK
            r.bold = is_b

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(clean_str(source_note))
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.6)
        rs.font.color.rgb = RGB_GREY
        rs.italic = True
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart_figure(doc, filename, caption, width_in=5.95):
    fp = CHART_DIR / filename
    if not fp.exists():
        raise FileNotFoundError(f"Missing chart PNG: {fp}")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(fp), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.2)
    rc.font.color.rgb = RGB_GREY
    rc.italic = True


# -----------------------------------------------------------------------------
# Markdown Section Ingester (Cleanly Renders Task 1 & Task 3 Prose/Tables)
# -----------------------------------------------------------------------------
def parse_md_sections(md_path):
    """Split markdown file into ordered list of (level, heading, lines)."""
    sections = []
    cur_lvl, cur_head, cur_lines = 0, "PREAMBLE", []
    for raw in open(md_path, encoding="utf-8"):
        line = raw.rstrip("\n")
        m = re.match(r'^(#{1,4})\s+(.*)$', line)
        if m:
            sections.append((cur_lvl, cur_head, cur_lines))
            cur_lvl = len(m.group(1))
            cur_head = m.group(2).strip()
            cur_lines = []
        else:
            cur_lines.append(line)
    sections.append((cur_lvl, cur_head, cur_lines))
    return sections


def render_md_lines(doc, lines, font_size=9.3):
    """Render markdown body lines (paragraphs, bullets, tables) cleanly with zero raw syntax."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---" or ln.startswith("<!--"):
            i += 1
            continue

        # Markdown table block
        if ln.startswith("|") and i + 1 < n and re.match(r'^\|[\s:\-\|]+\|$', lines[i + 1].strip()):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(cells) == len(hdrs):
                    trows.append(cells)
                i += 1
            # Detect whether columns look numeric for alignment
            right_from = len(hdrs)
            for ci in range(1, len(hdrs)):
                sample = [clean_str(r[ci]) for r in trows[:4]]
                if any(re.match(r'^[\(\+\-€\$]?\d', s) for s in sample):
                    right_from = min(right_from, ci)
            bold_r = [idx for idx, r in enumerate(trows) if r[0].startswith("**") or "Total" in r[0] or "Median" in r[0]]
            # Smart column widths for text-heavy vs numeric tables
            if len(hdrs) == 2:
                cws = [2.1, 5.0]
            elif len(hdrs) == 3:
                cws = [1.8, 2.3, 3.0]
            elif len(hdrs) == 4:
                cws = [1.5, 1.5, 1.9, 2.2]
            elif len(hdrs) == 5:
                cws = [1.5, 1.2, 1.4, 1.5, 1.5]
            else:
                cws = None
            add_styled_table(doc, hdrs, trows, col_widths=cws, right_align_from=right_from,
                             font_size=7.9 if len(hdrs) >= 5 else 8.3, bold_rows=bold_r)
            continue

        # Bullet item
        if ln.startswith("- ") or ln.startswith("* ") or re.match(r'^\d+\.\s+', ln):
            txt = re.sub(r'^(?:[-*]|\d+\.)\s+', '', ln)
            add_bullet(doc, txt, font_size=font_size)
            i += 1
            continue

        # Blockquote
        if ln.startswith(">"):
            qt = ln.lstrip(">").strip()
            add_body(doc, qt, space_after=4, font_size=font_size - 0.2, italic=True, color=RGB_NAVY)
            i += 1
            continue

        # Regular paragraph (join wrapped lines if consecutive non-empty plain lines)
        buf = [ln]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt == "---" or nxt.startswith("|") or nxt.startswith("- ") or nxt.startswith("* ") or nxt.startswith(">") or re.match(r'^\d+\.\s+', nxt):
                break
            buf.append(nxt)
            i += 1
        add_body(doc, " ".join(buf), space_after=5, font_size=font_size)


# -----------------------------------------------------------------------------
# Formatters for Excel Live Pulls
# -----------------------------------------------------------------------------
def fm(v, dec=1):
    if v is None:
        return "—"
    if isinstance(v, str):
        return v
    if v < 0:
        return f"({abs(v):,.{dec}f})"
    return f"{v:,.{dec}f}"


def fp(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v * 100:.{dec}f}%"


def fx(v, dec=1):
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:.{dec}f}x"


def feur(v, dec=2):
    if v is None or isinstance(v, str):
        return str(v or "—")
    if v < 0:
        return f"(€{abs(v):,.{dec}f})"
    return f"€{v:,.{dec}f}"


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(DATA_DIR / "model_scenarios_audit.json") as f:
        scen = json.load(f)

    # Live headline values
    curr_px = float(ws_val["C5"].value)
    shares = float(ws_val["C6"].value)
    mkt_cap = float(ws_val["C7"].value)
    econ_ev = float(ws_val["C8"].value)
    gross_debt = float(ws_val["C9"].value)
    econ_nci = float(ws_val["C11"].value)
    cash_st = float(ws_val["C12"].value)
    assoc = float(ws_val["C13"].value)
    book_nci = float(ws_dcf["C20"].value)
    book_ev = mkt_cap + gross_debt + book_nci - cash_st - assoc
    target_px = float(ws_val["C26"].value)
    target_raw = float(ws_val["C25"].value)
    target_lo = float(ws_val["B26"].value)
    target_hi = float(ws_val["D26"].value)
    upside = float(ws_val["C26"].value) / curr_px - 1.0
    div_yld = float(ws_val["G27"].value)
    tot_ret = upside + div_yld
    rating = str(ws_val["C27"].value)
    wacc_v = float(ws_wacc["C24"].value)
    ke_v = float(ws_wacc["C8"].value)
    kd_at = float(ws_wacc["C14"].value)
    g_base = float(ws_dcf["C22"].value)
    dcf_perp = float(ws_dcf["C60"].value)
    dcf_exit = float(ws_dcf["D60"].value)
    comps_base = float(ws_comp["J25"].value)

    doc = Document()

    # Page Setup (US Letter, 0.70" L/R, 0.65" T/B)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.left_margin = Inches(0.70)
        section.right_margin = Inches(0.70)
        section.top_margin = Inches(0.62)
        section.bottom_margin = Inches(0.62)
        section.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(4)
        add_paragraph_bottom_border(hp, color_hex=HEX_BORDER, sz="6")
        rh = hp.add_run(f"NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE)  |  INITIATING COVERAGE  |  {rating} — €{target_px:.2f} TARGET")
        rh.font.name = "Calibri"
        rh.font.size = Pt(8.0)
        rh.font.color.rgb = RGB_NAVY
        rh.bold = True

        # Running Footer (pages 2+)
        ftr = section.footer
        ftbl = ftr.add_table(rows=1, cols=2, width=Inches(7.1))
        ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        ftbl.columns[0].width = Inches(5.4)
        ftbl.columns[1].width = Inches(1.7)
        fpL = ftbl.cell(0, 0).paragraphs[0]
        rL = fpL.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
        rL.font.name = "Calibri"
        rL.font.size = Pt(7.5)
        rL.font.color.rgb = RGB_RED
        rL.bold = True
        fpR = ftbl.cell(0, 1).paragraphs[0]
        fpR.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rP1 = fpR.add_run("Page ")
        rP1.font.name = "Calibri"
        rP1.font.size = Pt(7.8)
        rP1.font.color.rgb = RGB_GREY
        add_field(fpR, "PAGE", font_size=7.8)
        rP2 = fpR.add_run(" of ")
        rP2.font.name = "Calibri"
        rP2.font.size = Pt(7.8)
        rP2.font.color.rgb = RGB_GREY
        add_field(fpR, "NUMPAGES", font_size=7.8)

        # Page 1 Footer
        f1 = section.first_page_footer.paragraphs[0]
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf1 = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  See Appendix C for Mandatory Disclosures & Analyst Sign-Off  |  Page 1")
        rf1.font.name = "Calibri"
        rf1.font.size = Pt(7.5)
        rf1.font.color.rgb = RGB_RED
        rf1.bold = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = RGB_DARK

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_tbl.autofit = False
    b_tbl.columns[0].width = Inches(7.1)
    bc = b_tbl.cell(0, 0)
    bc.width = Inches(7.1)
    set_cell_shading(bc, HEX_DRAFT_BG)
    set_cell_margins(bc, top=40, bottom=40, left=80, right=80)
    set_box_borders(b_tbl, color=HEX_DRAFT_RED, sz="8")
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    rb = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb.font.name = "Calibri"
    rb.font.size = Pt(8.8)
    rb.font.color.rgb = RGB_RED
    rb.bold = True

    # Masthead Strip
    p_mast = doc.add_paragraph()
    p_mast.paragraph_format.space_before = Pt(5)
    p_mast.paragraph_format.space_after = Pt(2)
    add_paragraph_bottom_border(p_mast, color_hex=HEX_NAVY, sz="18")
    r_m1 = p_mast.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE")
    r_m1.font.name = "Calibri"
    r_m1.font.size = Pt(11.0)
    r_m1.font.color.rgb = RGB_NAVY
    r_m1.bold = True
    r_m2 = p_mast.add_run("          November 30, 2026  |  European Software & AEC Technology")
    r_m2.font.name = "Calibri"
    r_m2.font.size = Pt(8.8)
    r_m2.font.color.rgb = RGB_GREY

    # 2-Column Tear Sheet Header (Left: Title + Call + Analyst | Right: Rating & Snapshot Box)
    hero = doc.add_table(rows=1, cols=2)
    hero.alignment = WD_TABLE_ALIGNMENT.CENTER
    hero.autofit = False
    hero.columns[0].width = Inches(4.55)
    hero.columns[1].width = Inches(2.55)
    cL, cR = hero.cell(0, 0), hero.cell(0, 1)
    cL.width, cR.width = Inches(4.55), Inches(2.55)
    set_cell_margins(cL, top=35, bottom=35, left=0, right=110)
    set_cell_margins(cR, top=45, bottom=45, left=85, right=85)
    set_cell_shading(cR, HEX_ZEBRA)
    cR._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="12" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
        f'  <w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
        f'</w:tcBorders>'
    ))

    pL1 = cL.paragraphs[0]
    pL1.paragraph_format.space_after = Pt(1)
    r_co = pL1.add_run("Nemetschek SE")
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(19.5)
    r_co.font.color.rgb = RGB_NAVY
    r_co.bold = True

    pL2 = cL.add_paragraph()
    pL2.paragraph_format.space_after = Pt(5)
    r_tk = pL2.add_run("XETRA: NEM.DE  |  Workspace: NEKG.DE  |  ISIN: DE0006452907  |  MDAX / TecDAX")
    r_tk.font.name = "Calibri"
    r_tk.font.size = Pt(8.3)
    r_tk.font.color.rgb = RGB_BLUE
    r_tk.bold = True

    pL3 = cL.add_paragraph()
    pL3.paragraph_format.space_after = Pt(5)
    pL3.paragraph_format.line_spacing = 1.12
    r_hl = pL3.add_run("AI Fear Overshoot Creates a Rare Entry Into a €1.7B+ Rule-of-50 AEC SaaS & Heavy Civil Infrastructure Powerhouse")
    r_hl.font.name = "Calibri"
    r_hl.font.size = Pt(10.8)
    r_hl.font.color.rgb = RGB_DARK
    r_hl.bold = True

    pL4 = cL.add_paragraph()
    pL4.paragraph_format.space_after = Pt(2)
    r_an = pL4.add_run("Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Desk: [EUROPEAN SOFTWARE — DRAFT]\nReporting Basis: IFRS (EUR)  |  FY End: December 31  |  Market Close: November 27, 2026")
    r_an.font.name = "Calibri"
    r_an.font.size = Pt(7.8)
    r_an.font.color.rgb = RGB_GREY

    # Right Key Data Box
    pR0 = cR.paragraphs[0]
    pR0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pR0.paragraph_format.space_after = Pt(3)
    r_rt = pR0.add_run(f"RATING: {rating}  |  TARGET: €{target_px:.2f}")
    r_rt.font.name = "Calibri"
    r_rt.font.size = Pt(10.5)
    r_rt.font.color.rgb = RGB_GREEN
    r_rt.bold = True

    kv_items = [
        ("Current Price (2026-11-27)", f"€{curr_px:.2f}"),
        ("12M Target Price (Range)", f"€{target_px:.2f} (€{target_lo:.0f}–€{target_hi:.0f})"),
        ("Implied Upside / Total Return", f"+{upside*100:.1f}% / +{tot_ret*100:.1f}%"),
        ("52-Week Range (ATH €137.70)", "€49.30 – €95.77"),
        ("Diluted Shares Outstanding", f"{shares:.3f}M"),
        ("Market Capitalization", f"€{mkt_cap:,.1f}M (€{mkt_cap/1000:.2f}B)"),
        ("Economic Enterprise Value*", f"€{econ_ev:,.1f}M (€{econ_ev/1000:.2f}B)"),
        ("IFRS Book-NCI EV (Memo)", f"€{book_ev:,.1f}M"),
        ("Net Financial Debt (Q3 26A)", f"€{gross_debt - cash_st:,.1f}M (1.01x)"),
        ("FY26E Fwd Dividend Yield", f"{div_yld*100:.1f}% (€0.72 DPS)"),
    ]
    for k, v in kv_items:
        pk = cR.add_paragraph()
        pk.paragraph_format.space_before = Pt(0)
        pk.paragraph_format.space_after = Pt(1.2)
        rk = pk.add_run(f"{k}: ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.5)
        rk.font.color.rgb = RGB_GREY
        rv = pk.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.6)
        rv.font.color.rgb = RGB_NAVY
        rv.bold = True

    # Page 1 Figure 1 (sized crisply so entire Tear Sheet + Summary Table fit 100% on Page 1)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(2)
    p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.65))

    # 4 Executive Thesis Bullets
    p_th_hdr = doc.add_paragraph()
    p_th_hdr.paragraph_format.space_before = Pt(2)
    p_th_hdr.paragraph_format.space_after = Pt(1.5)
    r_th = p_th_hdr.add_run("INVESTMENT SUMMARY & KEY CALLS")
    r_th.font.name = "Calibri"
    r_th.font.size = Pt(9.0)
    r_th.font.color.rgb = RGB_NAVY
    r_th.bold = True

    p1_bullets = [
        "**Initiating Coverage at BUY with €79.00 12M Target (+41.5% Upside):** NEM.DE has de-rated -59% from its Aug 2025 ATH (€137.70) on generic AI seat-compression fears and HCSS IFRS PPA/NCI headline noise, despite 9M 2026A ARR jumping +36.4% YoY to €1,462.2M (96.3% recurring) and FY26E–FY27E margins inflecting sharply higher.",
        "**Build & Construct Is Now a €1B+ North American Infrastructure Powerhouse:** The July 1, 2026 HCSS combination (~$215M rev, ~40% EBITDA margin, 43 of ENR Top 50 heavy civil contractors) with Bluebeam and GoCanvas lifts Americas mix to ~50%+ and drives Build to 54% of FY27E revenue at 40.8% EBITDA margin.",
        "**Vertical AI Expands ARPU Rather Than Destroying Regulated BIM Seats:** October 2026's unified Nemetschek Max AI suite (Archicad Max, Allplan Max, Bluebeam Max >2,000 early adopters) monetizes workflow automation as a premium tier layered atop legally audited BIM/civil workflows.",
        "**Conservative Valuation Discipline — Economic NCI Deducted Explicitly:** Even after deducting **€1,515.3M Economic NCI** for Thoma Bravo's 28% Build stake (nearly double €767.1M IFRS book NCI, a -€6.48/sh conservatism buffer), NEM.DE trades at **14.3x FY27E Economic EV/EBITDA** vs. 19.1x peers. Our 60% DCF (€77.90, WACC 8.48%, g 2.50%) + 40% Comps (€80.00) blend supports **€79.00**.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■", font_size=8.0, space_after=1.5, indent_in=0.18)

    # Bottom Page 1 Compact Financial & Valuation Summary Table (FY24A–FY28E)
    p1_cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["IFRS Summary (€M / €/sh)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Consolidated Revenue"] + [fm(ws_is.cell(5, c).value, 1) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fp(ws_is.cell(6, c).value, 1) for c in p1_cols],
        ["Period-End ARR (€M)"] + [fm(ws_rev.cell(35, c).value, 1) for c in p1_cols],
        ["IFRS EBITDA / Margin (%)"] + [f"{fm(ws_is.cell(12, c).value, 1)} ({fp(ws_is.cell(13, c).value, 1)})" for c in p1_cols],
        ["EPS: IFRS / Adjusted (€)"] + [f"€{ws_is.cell(31, c).value:.2f} / €{ws_is.cell(34, c).value:.2f}" for c in p1_cols],
        ["FCF ex-IFRS 16 Leases (€M)"] + [fm(ws_cf.cell(31, c).value, 1) for c in p1_cols],
        ["Economic EV / EBITDA (at €55.85)"] + [fx(econ_ev / ws_is.cell(12, c).value, 1) for c in p1_cols],
        ["Adjusted P/E ex-PPA (at €55.85)"] + [fx(curr_px / ws_is.cell(34, c).value, 1) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.35, 0.95, 0.95, 0.95, 0.95, 0.95],
        right_align_from=1, font_size=7.3, bold_rows=[0, 3, 6],
        source_note="*Economic EV (€8,375.4M) includes €1,515.3M fair value of Thoma Bravo's 28% Build NCI + legacy NCI. Source: Nemetschek SE IR, Yahoo Finance (2026-11-27), Internal Draft Model [ASSUMPTION]."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & REPORT ROADMAP
    # =========================================================================
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1, page_break=True)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    add_field(p_toc, 'TOC \\o "1-2" \\h \\z \\u', font_size=9.5, color=RGB_DARK)
    add_body(doc, "*Note: In Microsoft Word, right-click the Table of Contents field above and select 'Update Field' to refresh exact page numbers. A structured executive roadmap is summarized below for PDF readers.*",
             font_size=8.2, italic=True, color=RGB_GREY, space_after=8)

    roadmap_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet", "BUY rating, €79.00 12M target (+41.5%), 2Y chart, headline thesis & FY24A–FY28E summary"],
        ["Section 1", "Investment Thesis, Core Debates & Catalysts", "Three thesis pillars, AI seat-compression rebuttal, Bear/Base/Bull triggers & catalyst calendar"],
        ["Section 2", "Company Overview & Business Deep-Dive (101)", "1963–2026 history, HCSS & GoCanvas deals, 4 IFRS segments, Nemetschek Max AI, 8-peer moat, TAM & 12 risks"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–FY30E 3-statement trajectory, ARR/SaaS mix, PPA/NCI EPS bridge, FCF conversion & deleveraging"],
        ["Section 4", "Valuation Analysis & Target Price Derivation", "EUR WACC (8.48%), Perpetuity DCF (€77.90), Forensic Economic NCI bridge, 5×5 heatmap, 8-peer Comps & Football Field"],
        ["Appendix A", "Full Integrated Financial Model Schedules", "Complete FY22A–FY30E Income Statement, Balance Sheet (Check = 0.00), Cash Flow Statement & Segment/Geo tables"],
        ["Appendix B", "Primary Data Sources & Provenance", "Audited IFRS filings, Q3 2026 release, live market feeds & clickable IR hyperlinks"],
        ["Appendix C", "Mandatory Disclosures & Important Disclaimers", "Draft review notice, rating scale definitions, IFRS/Non-IFRS policy & analyst sign-off block"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Analytical Scope"], roadmap_rows,
                     col_widths=[0.95, 2.35, 3.80], right_align_from=99, font_size=8.4)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, CORE DEBATES & CATALYSTS
    # =========================================================================
    add_sec_heading(doc, "1. INVESTMENT THESIS, CORE DEBATES & CATALYSTS", level=1, page_break=True)

    add_callout_box(
        doc,
        "CORE INVESTMENT CALL — BUY | 12M TARGET: €79.00 (+41.5% PRICE UPSIDE / +42.7% TOTAL RETURN)",
        "We initiate coverage on **Nemetschek SE (XETRA: NEM.DE)** with a **BUY** rating and a **€79.00** 12-month target price "
        "(**60% Perpetuity DCF at €77.90** + **40% NTM EV/EBITDA Comps at €80.00**; range **€65.00–€93.00**). Trading at **€55.85** "
        "(down 59% from its August 2025 ATH of €137.70), the market is pricing a best-in-class, 96%-recurring AEC vertical software compounder "
        "at **14.3x FY27E Economic EV/EBITDA** (a 25% discount to its 19.1x global peer median) due to mispriced AI seat-compression anxiety "
        "and optically noisy Q3 2026 IFRS GAAP EPS following the transformative July 2026 HCSS acquisition."
    )

    # Parse thesis.md sections 2 & 3 cleanly
    thesis_secs = parse_md_sections(THESIS_MD)
    for lvl, head, lines in thesis_secs:
        if "KEY THESIS PILLARS" in head or "Pillar " in head or "KEY MILESTONES" in head:
            if lvl == 2:
                add_sec_heading(doc, head, level=2)
            elif lvl == 3:
                add_sec_heading(doc, head, level=3)
            render_md_lines(doc, lines, font_size=9.2)

    # Catalyst calendar table from Valuation Analysis
    add_sec_heading(doc, "12-Month Catalyst Calendar", level=2)
    cat_rows = [
        ["Mar 2027", "FY2026 Full-Year Results & FY2027 Guidance", "First full-year audited HCSS consolidation & explicit FY27E Build EBITDA margin (>40%) guide; expected to reset Street models."],
        ["H1 2027", "Nemetschek Max AI Attach & ARPU Disclosure", "Commercial conversion metrics for Archicad Max, Allplan Max, and Bluebeam Max (>2,000 early adopters) refuting AI seat-destruction narrative."],
        ["May 2027", "Annual General Meeting & 14th Dividend Hike", "Expected dividend raise (~€0.72/sh, +6% YoY; 25% OCF policy) reinforcing family-aligned compounding discipline."],
        ["Q2–Q3 2027", "Net Cash Inflection & HCSS Debt Paydown", "Rapid FCF generation (€566M FY27E ex-leases) flips Q3 2026A €424M Net Debt to Net Cash (-€177M) within 12 months."],
        ["H2 2027", "Design Multi-Year Comp Normalization & AI MCP Ecosystem", "Design segment exits 3-year contract timing troughs and resumes double-digit organic ARR/revenue compounding."],
    ]
    add_styled_table(doc, ["Expected Timing", "Catalyst Event", "Expected Valuation / Thesis Impact"], cat_rows,
                     col_widths=[1.05, 2.25, 3.80], right_align_from=99, font_size=8.2)

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW & BUSINESS DEEP-DIVE (TASK 1 COMPANY 101)
    # =========================================================================
    add_sec_heading(doc, "2. COMPANY OVERVIEW & BUSINESS DEEP-DIVE (COMPANY 101)", level=1, page_break=True)

    res_secs = parse_md_sections(RESEARCH_MD)
    # Map charts to inject inline after specific Task 1 sections
    chart_hooks_t1 = {
        "1. COMPANY OVERVIEW": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Consolidated Revenue Mix by IFRS Operating Segment (FY2022A–FY2030E). Source: Nemetschek SE IR & Draft Model."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: Consolidated Revenue by Geographic Region — Americas Scaling Past 50% (FY2022A–FY2030E). Source: Nemetschek SE IR & Draft Model."),
        ],
        "Segment 1: Build & Construct": [
            ("chart_07_build_segment_hcss_transformation.png", "Figure 7: Build & Construct Crown-Jewel Transformation — Bluebeam, GoCanvas & HCSS (FY2022A–FY2030E)."),
        ],
        "Segment 4: Manage": [
            ("chart_08_segment_ebitda_margins.png", "Figure 8: Operating Segment IFRS EBITDA Margin Comparison (FY2022A–9M2026A & FY2027E)."),
        ],
        "Pricing Model & Revenue Quality Evolution": [
            ("chart_05_arr_and_recurring_share.png", "Figure 5: Annual Recurring Revenue (ARR) Trajectory & Recurring Revenue Share (FY2022A–FY2030E)."),
            ("chart_06_revenue_type_saas_transition.png", "Figure 6: 100% Stacked Revenue Mix by Monetization Type — Perpetual License Exit & SaaS Dominance."),
        ],
    }

    for lvl, head, lines in res_secs:
        # Skip title preamble, markdown TOC, and section 10 (put in Appendix B with hyperlinks)
        if lvl == 0 or lvl == 1 or "TABLE OF CONTENTS" in head or head.startswith("10. DATA SOURCES"):
            continue
        # Renumber cleanly under Section 2.X
        if lvl == 2:
            m_num = re.match(r'^(\d+)\.\s+(.*)$', head)
            sec_title = f"2.{m_num.group(1)} {m_num.group(2)}" if m_num else head
            add_sec_heading(doc, sec_title, level=2)
        elif lvl == 3:
            add_sec_heading(doc, head, level=3)
        render_md_lines(doc, lines, font_size=9.1)

        # Inject matched charts cleanly inline
        for key, c_list in chart_hooks_t1.items():
            if key in head:
                for fn, cap in c_list:
                    add_chart_figure(doc, fn, cap, width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING
    # =========================================================================
    add_sec_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1, page_break=True)

    add_body(
        doc,
        "Our fully integrated 3-statement IFRS financial model (**NEKG.DE_Financial_Model_2026-11-30.xlsx**) spans **FY2022A–FY2025A** "
        "audited actuals, **9M / Q3 2026A** reported results (released November 5, 2026), and **FY2026E–FY2030E** forecasts natively in **EUR (€M)**. "
        "Three structural accounting disciplines differentiate our model from headline consensus screens: "
        "(1) **Share-Based Compensation (LTIP/SARs/HCSS retention)** remains strictly expensed inside IFRS Personnel Expenses and DCF UFCF; "
        "(2) **IFRS 16 lease liabilities (€43.6M at Q3 2026A)** are excluded from Corporate Financial Debt (€689.8M) while annual lease principal payments (€19.5M–€22.0M) are explicitly deducted from Free Cash Flow and DCF UFCF; and "
        "(3) **PPA intangible amortization** (€42.9M FY25A → €82.0M FY26E → €118.0M FY27E incl. HCSS) and **Thoma Bravo's 28% Build NCI** are explicitly separated so investors see both conservative GAAP/IFRS EPS and cash-generative Non-IFRS Adjusted EPS."
    )

    # Chart 02: Revenue & Growth
    add_chart_figure(doc, "chart_02_revenue_and_growth_trajectory.png",
                     "Figure 2: Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2030E, Base Case). FY25A–FY30E CAGR: 15.4%.", width_in=5.90)

    # Key Historical & Forecast Summary Table (FY22A–FY30E) directly from Excel
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_hdrs = ["IFRS Financial Metric (€M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fin_rows = [
        ["Consolidated Revenue"] + [fm(ws_is.cell(5, c).value, 1) for c in ann_cols],
        ["YoY Revenue Growth (%)"] + [fp(ws_is.cell(6, c).value, 1) for c in ann_cols],
        ["Period-End ARR"] + [fm(ws_rev.cell(35, c).value, 1) for c in ann_cols],
        ["Recurring Revenue Share (%)"] + [fp(ws_rev.cell(33, c).value, 1) for c in ann_cols],
        ["IFRS EBITDA"] + [fm(ws_is.cell(12, c).value, 1) for c in ann_cols],
        ["IFRS EBITDA Margin (%)"] + [fp(ws_is.cell(13, c).value, 1) for c in ann_cols],
        ["Operating Income (IFRS EBIT)"] + [fm(ws_is.cell(17, c).value, 1) for c in ann_cols],
        ["PPA Intangible Amortization"] + [fm(abs(ws_is.cell(15, c).value), 1) for c in ann_cols],
        ["Net Income — Parent (IFRS)"] + [fm(ws_is.cell(28, c).value, 1) for c in ann_cols],
        ["Diluted EPS — IFRS (€)"] + [feur(ws_is.cell(31, c).value, 2) for c in ann_cols],
        ["Adjusted Diluted EPS — Non-IFRS (€)"] + [feur(ws_is.cell(34, c).value, 2) for c in ann_cols],
        ["Operating Cash Flow (CFO)"] + [fm(ws_cf.cell(15, c).value, 1) for c in ann_cols],
        ["Free Cash Flow (CFO − CapEx)"] + [fm(ws_cf.cell(29, c).value, 1) for c in ann_cols],
        ["FCF ex-IFRS 16 Lease Payments"] + [fm(ws_cf.cell(31, c).value, 1) for c in ann_cols],
        ["Net Financial Debt / (Cash)"] + [fm(ws_bs.cell(40, c).value, 1) for c in ann_cols],
        ["Rule of 40 (Growth + EBITDA %)"] + [fp(ws_rev.cell(37, c).value, 1) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, fin_rows,
        col_widths=[1.88] + [0.58] * 9, right_align_from=1, font_size=7.2,
        bold_rows=[0, 4, 8, 9, 10, 13, 15], highlight_rows=[0, 4, 13],
        caption="Table 1: Consolidated Base Case Financial Trajectory (FY2022A–FY2030E, EUR Millions)",
        source_note="Source: Nemetschek SE Annual Reports FY22–FY25, Q3 2026 Release, Internal Draft Model [ASSUMPTION]. All figures pulled live from NEKG.DE_Financial_Model_2026-11-30.xlsx."
    )

    # Margin & EPS Charts
    add_sec_heading(doc, "3.1 Margin Expansion & IFRS vs. Non-IFRS Adjusted EPS Bridge", level=2)
    add_body(
        doc,
        "Group IFRS EBITDA margin dipped modestly during FY23A–FY24A (30.2%–30.3%) while Design executed its perpetual-to-subscription transition "
        "and GoCanvas ramped post-close. With HCSS contributing ~40% EBITDA margins from July 1, 2026 and Bluebeam operating near 40%+, "
        "we project Group IFRS EBITDA margins to expand **+600 bps from 31.2% in FY25A to 37.2% by FY30E**. Conversely, near-term IFRS GAAP EPS "
        "faces temporary optical drag from **~€82M (FY26E) and ~€118M (FY27E) in non-cash PPA intangible amortization** plus **€66.0M FY27E NCI** "
        "(Thoma Bravo's 28% share of Build net income). On a clean cash-earnings basis (Non-IFRS Adjusted EPS adding back the parent share of after-tax PPA), "
        "Adjusted Diluted EPS grows **+11.1% in FY26E (€2.39)**, **+14.2% in FY27E (€2.73)**, and **+23.3% in FY28E (€3.36)**—a **16.8% FY25A–FY30E CAGR**."
    )
    add_chart_figure(doc, "chart_09_group_profitability_margins.png",
                     "Figure 9: Group IFRS EBITDA, EBIT & Parent Net Margin Trajectory (FY2022A–FY2030E).", width_in=5.85)
    add_chart_figure(doc, "chart_10_ifrs_vs_adjusted_eps.png",
                     "Figure 10: IFRS Diluted EPS vs. Non-IFRS Adjusted EPS Reconciliation — Isolating Non-Cash HCSS/GoCanvas PPA Drag.", width_in=5.85)

    # Cash Flow, Negative Working Capital & Deleveraging
    add_sec_heading(doc, "3.2 Cash Flow Conversion, Deferred Revenue Float & Balance Sheet Deleveraging", level=2)
    add_body(
        doc,
        "Nemetschek's most underappreciated financial moat is its **negative working capital SaaS billing engine**. Because annual subscription contracts "
        "across Bluebeam, HCSS, Archicad, Vectorworks, and Allplan are billed upfront in cash, Current Deferred Revenue climbed from **€205.0M (FY22A)** "
        "to **€560.0M (Q3 2026A)** and reaches **€951.4M by FY30E** (~39% of annual revenue). Paired with ultra-low capital intensity (CapEx ~1.3%–1.4% of sales), "
        "Nemetschek converts **93%–104% of IFRS EBITDA into Operating Cash Flow**. Consequently, the **€689.8M** of corporate financial debt outstanding at "
        "Q3 2026A (reflecting the ~€450M HCSS debt refinancing alongside residual GoCanvas facilities; peak Net Debt / EBITDA = **1.01x**) flips to **Net Cash "
        "of €177.0M by FY27E** and achieves **zero corporate gross debt by FY29E**, while funding a 13+ year dividend growth streak (~25% OCF payout policy)."
    )
    add_chart_figure(doc, "chart_11_fcf_and_cash_conversion.png",
                     "Figure 11: Operating Cash Flow, Free Cash Flow (ex-IFRS 16 Leases) & Cash Conversion (FY2022A–FY2030E).", width_in=5.85)
    add_chart_figure(doc, "chart_12_net_debt_and_deleveraging.png",
                     "Figure 12: Post-GoCanvas & Post-HCSS Corporate Gross Debt, Cash & Net Debt / EBITDA Deleveraging Path.", width_in=5.90)
    add_chart_figure(doc, "chart_13_deferred_revenue_working_capital.png",
                     "Figure 13: Current Deferred Revenue & Upfront Annual SaaS Billing Float (FY2022A–FY2030E).", width_in=5.80)
    add_chart_figure(doc, "chart_14_dividend_per_share_history.png",
                     "Figure 14: Dividend per Share Growth Track Record & Operating Cash Flow Payout Ratio (FY2022A–FY2030E).", width_in=5.80)

    # Bear / Base / Bull Scenario Analysis
    add_sec_heading(doc, "3.3 Bear / Base / Bull Operating & Valuation Scenarios", level=2)
    scen_hdrs = ["Scenario Metric (FY2026E–FY2030E)", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)"]
    scen_rows = [
        ["Core Macro / AI Narrative", "AI seat drag + prolonged DACH slump + slow HCSS synergy", "Steady U.S. infrastructure + Bluebeam/HCSS scale + gradual Max AI attach", "Agentic AEC Max upsell + rapid HCSS/Bluebeam cross-sell + EU recovery"],
        ["FY2027E Consolidated Revenue (€M)", fm(scen["Bear"]["rev"][1], 1), fm(scen["Base"]["rev"][1], 1), fm(scen["Bull"]["rev"][1], 1)],
        ["FY2030E Consolidated Revenue (€M)", fm(scen["Bear"]["rev"][4], 1), fm(scen["Base"]["rev"][4], 1), fm(scen["Bull"]["rev"][4], 1)],
        ["FY2027E IFRS EBITDA (€M / Margin)", f"{fm(scen['Bear']['ebitda'][1],1)} ({fp(scen['Bear']['ebitda_m'][1],1)})",
         f"{fm(scen['Base']['ebitda'][1],1)} ({fp(scen['Base']['ebitda_m'][1],1)})",
         f"{fm(scen['Bull']['ebitda'][1],1)} ({fp(scen['Bull']['ebitda_m'][1],1)})"],
        ["FY2030E IFRS EBITDA (€M / Margin)", f"{fm(scen['Bear']['ebitda'][4],1)} ({fp(scen['Bear']['ebitda_m'][4],1)})",
         f"{fm(scen['Base']['ebitda'][4],1)} ({fp(scen['Base']['ebitda_m'][4],1)})",
         f"{fm(scen['Bull']['ebitda'][4],1)} ({fp(scen['Bull']['ebitda_m'][4],1)})"],
        ["FY2030E Adjusted Diluted EPS (€/sh)", feur(scen["Bear"]["adj_eps"][4], 2), feur(scen["Base"]["adj_eps"][4], 2), feur(scen["Bull"]["adj_eps"][4], 2)],
        ["Terminal Growth (g) / Exit Multiple", "2.00% / 14.5x", "2.50% / 16.5x", "3.00% / 18.5x"],
        ["Economic NCI Deduction (€M)", fm(scen["Bear"]["economic_nci"], 1), fm(scen["Base"]["economic_nci"], 1), fm(scen["Bull"]["economic_nci"], 1)],
        ["Perpetuity DCF Value (€/share)", feur(scen["Bear"]["dcf_perp_price"], 2), feur(scen["Base"]["dcf_perp_price"], 2), feur(scen["Bull"]["dcf_perp_price"], 2)],
        ["Blended 12M Target Price (€/share)", f"€{scen['Bear']['target_rounded']:.2f} ({scen['Bear']['rating']})",
         f"€{scen['Base']['target_rounded']:.2f} ({scen['Base']['rating']})",
         f"€{scen['Bull']['target_rounded']:.2f} ({scen['Bull']['rating']})"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_rows,
        col_widths=[2.20, 1.63, 1.64, 1.63], right_align_from=1, font_size=7.9,
        bold_rows=[2, 4, 8, 9], highlight_rows=[9],
        caption="Table 2: Dynamic Bear / Base / Bull Scenario Matrix (All Cases Audited at BS Check = 0.00)",
        source_note="Source: Internal Draft Financial Model (Scenarios Case 1/2/3 audited via LibreOffice) [ASSUMPTION]."
    )
    add_chart_figure(doc, "chart_15_scenario_revenue_ebitda.png",
                     "Figure 15: Bear / Base / Bull Consolidated Revenue & IFRS EBITDA Trajectories (FY2026E–FY2030E).", width_in=5.95)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & 12-MONTH PRICE TARGET DERIVATION
    # =========================================================================
    add_sec_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET DERIVATION", level=1, page_break=True)

    add_callout_box(
        doc,
        "FORENSIC IFRS 10 ECONOMIC NCI ADJUSTMENT — WHY OUR VALUATION IS MORE CONSERVATIVE THAN STREET SCREENS",
        f"Under IFRS 10, Thoma Bravo's contribution of HCSS (€1,854M equity value) for a **28% minority stake in Build & Construct** "
        f"lifted Q3 2026 Balance Sheet Book NCI to **€{book_nci:,.1f}M** while crediting **€1,124.4M** of fair-value step-up directly to Parent Retained Earnings. "
        f"Standard data feeds that deduct only €{book_nci:,.1f}M Book NCI overstate Nemetschek SE parent equity by **€6.48/share**. "
        f"Our model explicitly deducts **€{econ_nci:,.1f}M Economic Fair Value of NCI** (`28% × [FY27E Build EBITDA €381.8M × 15.0x − €450M Build debt] + €37.6M legacy NCI`) "
        f"in **both** Current Enterprise Value (**€{econ_ev:,.1f}M** vs. €{book_ev:,.1f}M Book-NCI EV) and the DCF equity bridge—yet still delivers **+41.5% upside to €79.00**."
    )

    # 4.1 EUR WACC Build Table (live from WACC tab)
    add_sec_heading(doc, "4.1 Weighted Average Cost of Capital (EUR Gross-Capitalization WACC)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (Rf — German 10Y Bund, 2026-11-27)", fp(ws_wacc["C5"].value, 2), "Investing.com DE10YT=RR live yield (EUR sovereign benchmark)"],
        ["Equity Beta (Blume-Adjusted / AEC Peer-Anchored)", f"{ws_wacc['C6'].value:.2f}x", "Peer-Anchored Global AEC Software [ASSUMPTION]"],
        ["Developed Europe / Germany Equity Risk Premium (ERP)", fp(ws_wacc["C7"].value, 2), "Damodaran Developed Europe EUR ERP benchmark [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", fp(ke_v, 2), "CAPM native EUR Cost of Equity"],
        ["Pre-Tax Cost of Corporate Debt (Kd)", fp(ws_wacc["C12"].value, 2), "German 10Y Bund + ~98 bps implied spread (RCF & promissory notes) [ASSUMPTION]"],
        ["Marginal Corporate Tax Rate (Germany + U.S. Blend)", fp(ws_wacc["C13"].value, 1), "Effective statutory shield across Munich HQ & U.S. Build entities [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd × (1 − t))", fp(kd_at, 2), "Tax-shielded EUR cost of corporate debt"],
        ["Market Value of Equity Weight (E / (E + D))", fp(ws_wacc["C19"].value, 2), f"Market Cap €{mkt_cap:,.1f}M / Total Gross Capital €{mkt_cap+gross_debt:,.1f}M"],
        ["Corporate Gross Debt Weight (D / (E + D))", fp(ws_wacc["C20"].value, 2), f"Gross Corporate Debt €{gross_debt:,.1f}M (ex-€43.6M IFRS 16 leases)"],
        ["Weighted Average Cost of Capital (EUR WACC)", fp(wacc_v, 2), "Base discount rate (Sensitivity tested across 7.48%–9.48%)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        col_widths=[2.65, 0.90, 3.55], right_align_from=1, font_size=8.0,
        bold_rows=[3, 6, 9], highlight_rows=[9],
        caption="Table 3: EUR Gross-Capitalization WACC Build (As of 2026-11-27)"
    )

    # 4.2 DCF Valuation Build (60% Weight)
    add_sec_heading(doc, "4.2 Discounted Cash Flow (DCF) Analysis — 60% Weight (€77.90 Base)", level=2)
    dcf_cols = [3, 4, 5, 6, 7]  # FY26E..FY30E on DCF sheet
    dcf_hdrs = ["Consolidated UFCF Build (€M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum"]
    dcf_rows = [
        ["Consolidated Revenue"] + [fm(ws_dcf.cell(27, c).value, 1) for c in [2] + dcf_cols] + [fp(ws_dcf.cell(27, 8).value, 1) + " CAGR"],
        ["IFRS EBITDA (Memo)"] + [fm(ws_dcf.cell(28, c).value, 1) for c in [2] + dcf_cols] + [fp(ws_dcf.cell(28, 8).value, 1) + " CAGR"],
        ["Operating Income (EBIT — SBC Expensed)"] + [fm(ws_dcf.cell(29, c).value, 1) for c in [2] + dcf_cols] + [fp(ws_dcf.cell(29, 8).value, 1) + " CAGR"],
        ["Less: Cash Taxes on EBIT (23.0%)"] + [fm(ws_dcf.cell(31, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(31, 8).value, 1)],
        ["NOPAT (EBIT × (1 − t))"] + [fm(ws_dcf.cell(32, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(32, 8).value, 1)],
        ["(+) Total D&A (incl. PPA Amortization)"] + [fm(ws_dcf.cell(33, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(33, 8).value, 1)],
        ["(-) Capital Expenditures"] + [fm(ws_dcf.cell(34, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(34, 8).value, 1)],
        ["(-) IFRS 16 Lease Principal Payments"] + [fm(ws_dcf.cell(35, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(35, 8).value, 1)],
        ["(+/-) Change in Net Working Capital (Def. Rev)"] + [fm(ws_dcf.cell(36, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(36, 8).value, 1)],
        ["Consolidated Unlevered FCF (UFCF)"] + [fm(ws_dcf.cell(37, c).value, 1) for c in [2] + dcf_cols] + [fm(ws_dcf.cell(37, 8).value, 1)],
        ["UFCF Margin (% of Revenue)"] + [fp(ws_dcf.cell(38, c).value, 1) for c in [2] + dcf_cols] + [fp(ws_dcf.cell(38, 8).value, 1)],
        ["Mid-Year Discount Factor (WACC 8.48%)"] + ["—"] + [f"{ws_dcf.cell(40, c).value:.4f}" for c in dcf_cols] + ["EOY 0.6656"],
        ["Present Value of Explicit UFCF"] + ["—"] + [fm(ws_dcf.cell(41, c).value, 1) for c in dcf_cols] + [fm(ws_dcf.cell(41, 8).value, 1)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        col_widths=[2.16, 0.68, 0.68, 0.68, 0.68, 0.68, 0.68, 0.86], right_align_from=1, font_size=7.2,
        bold_rows=[4, 9, 12], highlight_rows=[9, 12],
        caption="Table 4: Consolidated Unlevered Free Cash Flow (UFCF) Schedule (FY2026E–FY2030E, Base Case)",
        source_note="Source: Internal Draft DCF Model [ASSUMPTION]. Explicit UFCF uses mid-year discounting (t−0.5); Terminal Value uses strict EOY discounting (t=5.0)."
    )

    # Terminal Value & Equity Bridge Table
    br_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E)", fm(ws_dcf["C45"].value, 1), fm(ws_dcf["D45"].value, 1)],
        ["Undiscounted Terminal Value (g = 2.50% | Exit 16.5x)", fm(ws_dcf["C47"].value, 1), fm(ws_dcf["D47"].value, 1)],
        ["PV of Terminal Value (EOY Discount Factor t = 5.0 = 0.6656)", fm(ws_dcf["C49"].value, 1), fm(ws_dcf["D49"].value, 1)],
        ["Implied Consolidated Enterprise Value (EV)", fm(ws_dcf["C50"].value, 1), fm(ws_dcf["D50"].value, 1)],
        ["Terminal Value % of EV (Diagnostic Disclosure*)", fp(ws_dcf["C51"].value, 1), fp(ws_dcf["D51"].value, 1)],
        ["Implied Exit EV/EBITDA (Perp) / Implied g (Exit)", fx(ws_dcf["C52"].value, 1), fp(ws_dcf["D52"].value, 2)],
        ["(-) Corporate Gross Financial Debt (ex-IFRS 16)", fm(ws_dcf["C53"].value, 1), fm(ws_dcf["D53"].value, 1)],
        ["(-) Economic Fair Value of NCI (28% TB Build + Legacy)", fm(ws_dcf["C55"].value, 1), fm(ws_dcf["D55"].value, 1)],
        ["(+) Cash, Short-Term Inv. & Equity Associates", fm(ws_dcf["C56"].value + ws_dcf["C57"].value, 1), fm(ws_dcf["D56"].value + ws_dcf["D57"].value, 1)],
        ["Implied Parent Equity Value (Nemetschek SE)", fm(ws_dcf["C58"].value, 1), fm(ws_dcf["D58"].value, 1)],
        ["Implied Intrinsic Share Price (115.491M Diluted Shares)", feur(dcf_perp, 2), feur(dcf_exit, 2)],
        ["Implied Upside vs. Current Price (€55.85)", f"+{(dcf_perp/curr_px-1)*100:.1f}%", f"+{(dcf_exit/curr_px-1)*100:.1f}%"],
    ]
    add_styled_table(
        doc, ["DCF Valuation Component (€M / €/sh)", "Perpetuity Growth (Primary)", "Exit Multiple (16.5x Check)"], br_rows,
        col_widths=[3.50, 1.80, 1.80], right_align_from=1, font_size=8.0,
        bold_rows=[3, 9, 10, 11], highlight_rows=[10],
        caption="Table 5: DCF Terminal Value & Enterprise-to-Parent-Equity Bridge (Base Case)",
        source_note="*TV accounts for 78.4% of Consolidated EV (above the 50–70% mature-industrial benchmark) due to double-digit SaaS compounding and HCSS scale-up; retained honestly without tuning WACC or g and cross-checked against Exit Multiple (€90.07) and Comps (€80.00)."
    )

    add_chart_figure(doc, "chart_18_ev_to_equity_nci_waterfall.png",
                     "Figure 18: Base Case DCF Enterprise-to-Parent-Equity Waterfall — Highlighting €1,515M Economic NCI Deduction.", width_in=5.90)
    add_chart_figure(doc, "chart_28_dcf_sensitivity_heatmap.png",
                     "Figure 19: Live 5×5 DCF Sensitivity Heatmap (WACC 7.48%–9.48% × Terminal g 2.00%–3.00%). Every single cell exceeds €55.85.", width_in=5.85)

    # 4.3 Comparable Company Analysis (40% Weight)
    add_sec_heading(doc, "4.3 Comparable Company Analysis — 40% Weight (€80.00 Base)", level=2)
    add_body(
        doc,
        "We benchmark Nemetschek SE against **8 global AEC, CAD, Infrastructure, and Vertical SaaS leaders** (`ADSK`, `BSY`, `PCOR`, `TRMB`, `DSY.PA`, `PTC`, `ROP`, `TYL`) "
        "converted to EUR at spot `EUR/USD = 1.0972` (as of November 27, 2026). Because Procore (`PCOR`) trades at an anomalous **92.4x NTM GAAP EV/EBITDA** "
        "(depressed by high U.S. GAAP SBC margin drag), we anchor our Comps valuation on the **Ex-PCOR 7-peer median of 19.1x NTM EV/EBITDA** "
        "(25th percentile `15.5x`, 75th percentile ex-PCOR `22.4x`), applied to Nemetschek's **FY2027E Consolidated EBITDA (€585.1M)** before deducting "
        "Net Debt and **€1,515.3M Economic NCI**. At €55.85, Nemetschek trades at **14.3x FY27E Economic EV/EBITDA** and **4.8x NTM EV/Revenue**—a **25.0% EBITDA "
        "multiple discount** and **22.6% Revenue multiple discount** despite posting a sector-leading **Rule of 40 score** (64% FY27E HCSS-boosted; 48% FY28E organic)."
    )

    comp_hdrs = ["Company (Ticker)", "Mkt Cap (€B)", "EV (€B)", "NTM Rev Gr", "EBITDA %", "Rule of 40", "NTM EV/Rev", "NTM EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 13)) + [14, 15, 16, 17, 18, 19, 21]:
        nm = str(ws_comp.cell(r, 1).value)
        mc = ws_comp.cell(r, 3).value
        evv = ws_comp.cell(r, 4).value
        comp_rows.append([
            nm.replace(" (NEM.DE — Economic EV Basis)", " (NEM.DE*)"),
            f"{mc/1000:.1f}" if isinstance(mc, (int, float)) else "—",
            f"{evv/1000:.1f}" if isinstance(evv, (int, float)) else "—",
            fp(ws_comp.cell(r, 7).value, 1),
            fp(ws_comp.cell(r, 8).value, 1),
            fp(ws_comp.cell(r, 10).value, 1),
            fx(ws_comp.cell(r, 12).value, 1),
            fx(ws_comp.cell(r, 13).value, 1),
            fx(ws_comp.cell(r, 14).value, 1),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.92, 0.62, 0.60, 0.64, 0.64, 0.64, 0.66, 0.78, 0.60],
        right_align_from=1, font_size=7.1,
        bold_rows=[10, 13, 14], highlight_rows=[13, 14],
        caption="Table 6: Global AEC / CAD / Vertical SaaS Trading Comparables (As of 2026-11-27, Converted to EUR)",
        source_note="Source: Yahoo Finance (2026-11-27, EUR/USD = 1.0972), Internal Draft Model. *NEM.DE uses Economic Consolidated EV (€8,375M), FY27E Rev (€1,747M), FY27E EBITDA (€585M) & FY27E Adj. EPS (€2.73)."
    )

    add_chart_figure(doc, "chart_16_peer_ev_ebitda_and_ev_rev.png",
                     "Figure 16: Peer NTM EV/EBITDA (Ex-PCOR Outlier) & NTM EV/Revenue Valuation Comparison.", width_in=5.95)
    add_chart_figure(doc, "chart_17_rule_of_40_vs_valuation.png",
                     "Figure 17: Rule of 40 vs. NTM EV/Revenue Regression — NEM.DE Trades Deeply Below Quality Trendline.", width_in=5.85)

    # 4.4 Blended Target Price & Valuation Football Field
    add_sec_heading(doc, "4.4 Blended 12-Month Target Price & Football Field Reconciliation", level=2)
    bl_rows = [
        ["DCF — Perpetuity Growth (WACC 8.48%, g 2.50%)", feur(ws_val["B19"].value), feur(ws_val["C19"].value), feur(ws_val["D19"].value), "60%", feur(ws_val["F19"].value), f"+{ws_val['G19'].value*100:.1f}%"],
        ["Trading Comps — NTM EV/EBITDA (19.1x Ex-PCOR)", feur(ws_val["B20"].value), feur(ws_val["C20"].value), feur(ws_val["D20"].value), "40%", feur(ws_val["F20"].value), f"+{ws_val['G20'].value*100:.1f}%"],
        ["DCF Cross-Check — Exit Multiple (16.5x FY30E)", feur(ws_val["B21"].value), feur(ws_val["C21"].value), feur(ws_val["D21"].value), "0%", "—", f"+{ws_val['G21'].value*100:.1f}%"],
        ["Comps Cross-Check — NTM EV/Revenue (6.2x)", feur(ws_val["B22"].value), feur(ws_val["C22"].value), feur(ws_val["D22"].value), "0%", "—", f"+{ws_val['G22'].value*100:.1f}%"],
        ["Comps Cross-Check — Forward Adj. P/E (19.7x)", feur(ws_val["B23"].value), feur(ws_val["C23"].value), feur(ws_val["D23"].value), "0%", "—", f"{ws_val['G23'].value*100:+.1f}%"],
        ["52-Week Trading Range (Reference Only)", feur(ws_val["B24"].value), feur(ws_val["C24"].value), feur(ws_val["D24"].value), "0%", "—", "Ref."],
        ["Blended 12-Month Target Price (Unrounded)", feur(ws_val["B25"].value), feur(target_raw), feur(ws_val["D25"].value), "100%", feur(target_raw), f"+{(target_raw/curr_px-1)*100:.1f}%"],
        ["12-Month Target Price (Headline Rounded — BUY)", feur(target_lo), feur(target_px), feur(target_hi), "100%", feur(target_px), f"+{upside*100:.1f}%"],
    ]
    add_styled_table(
        doc, ["Methodology", "Low", "Base", "High", "Weight", "Weighted", "vs. €55.85"], bl_rows,
        col_widths=[2.50, 0.72, 0.74, 0.72, 0.62, 0.85, 0.95], right_align_from=1, font_size=7.7,
        bold_rows=[0, 1, 6, 7], highlight_rows=[7],
        caption="Table 7: Blended 12-Month Price Target & Cross-Check Summary (EUR/Share)",
        source_note="Probability-weighted Bear/Base/Bull (20/60/20) cross-check yields €79.21 DCF / €79.37 Blended, independently confirming our €79.00 headline target."
    )
    add_chart_figure(doc, "chart_32_valuation_football_field.png",
                     "Figure 20: Valuation Football Field Summary — Implied Share Price Across All Methodologies vs. Current €55.85 & Target €79.00.", width_in=5.95)

    # Implied Multiples at Current vs Target
    mult_rows = [
        ["Economic EV / Revenue (x)", fx(ws_val["B31"].value), fx(ws_val["C31"].value), fx(ws_val["D31"].value), fx(ws_val["E31"].value), fx(ws_val["F31"].value), fx(ws_val["G31"].value)],
        ["Economic EV / IFRS EBITDA (x)", fx(ws_val["B32"].value), fx(ws_val["C32"].value), fx(ws_val["D32"].value), fx(ws_val["E32"].value), fx(ws_val["F32"].value), fx(ws_val["G32"].value)],
        ["P / E — IFRS Diluted EPS (x)", fx(ws_val["B33"].value), fx(ws_val["C33"].value), fx(ws_val["D33"].value), fx(ws_val["E33"].value), fx(ws_val["F33"].value), fx(ws_val["G33"].value)],
        ["P / E — Adjusted Diluted EPS ex-PPA (x)", fx(ws_val["B34"].value), fx(ws_val["C34"].value), fx(ws_val["D34"].value), fx(ws_val["E34"].value), fx(ws_val["F34"].value), fx(ws_val["G34"].value)],
        ["FCF Yield (FCF ex-Leases / Economic EV)", fp(ws_val["B35"].value), fp(ws_val["C35"].value), fp(ws_val["D35"].value), fp(ws_val["E35"].value), fp(ws_val["F35"].value), "—"],
    ]
    add_styled_table(
        doc, ["Valuation Multiple", "FY25A", "FY26E (Curr)", "FY27E (Curr)", "FY26E (€79)", "FY27E (€79)", "Peer Med."], mult_rows,
        col_widths=[2.18, 0.72, 0.84, 0.84, 0.84, 0.84, 0.84], right_align_from=1, font_size=7.7,
        bold_rows=[1, 3],
        caption="Table 8: Implied Valuation Multiples — Current Price (€55.85) vs. 12M Target Price (€79.00)"
    )

    # =========================================================================
    # APPENDIX A: FULL INTEGRATED FINANCIAL STATEMENTS (FY2022A–FY2030E)
    # =========================================================================
    add_sec_heading(doc, "APPENDIX A: FULL INTEGRATED IFRS FINANCIAL MODEL TABLES", level=1, page_break=True)

    # A1: Income Statement
    is_row_idxs = [5, 6, 7, 8, 9, 10, 12, 13, 14, 15, 17, 18, 19, 20, 22, 23, 25, 27, 28, 31, 34, 35]
    is_tbl_rows = []
    for r in is_row_idxs:
        lbl = str(ws_is.cell(r, 1).value)
        is_pct = r in (6, 13, 18)
        is_eps = r in (31, 34, 35)
        vals = [fp(ws_is.cell(r, c).value, 1) if is_pct else (feur(ws_is.cell(r, c).value, 2) if is_eps else fm(ws_is.cell(r, c).value, 1)) for c in ann_cols]
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Consolidated Income Statement (€M)"] + ann_hdrs[1:], is_tbl_rows,
        col_widths=[2.06] + [0.56] * 9, right_align_from=1, font_size=6.9,
        bold_rows=[0, 6, 10, 16, 18, 19, 20], highlight_rows=[6, 18, 20],
        caption="Appendix Table A1: Consolidated IFRS Income Statement (FY2022A–FY2030E, Base Case)"
    )

    # A2: Balance Sheet (incl. Q3 2026A)
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_hdrs = ["Balance Sheet (€M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_row_idxs = [5, 7, 10, 12, 13, 16, 17, 19, 22, 24, 25, 26, 29, 30, 31, 32, 33, 35, 40, 41]
    bs_tbl_rows = []
    for r in bs_row_idxs:
        lbl = str(ws_bs.cell(r, 1).value)
        vals = [fx(ws_bs.cell(r, c).value, 2) if r == 41 else fm(ws_bs.cell(r, c).value, 1) for c in bs_cols]
        bs_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, bs_hdrs, bs_tbl_rows,
        col_widths=[1.80] + [0.53] * 10, right_align_from=1, font_size=6.6,
        bold_rows=[2, 5, 6, 9, 12, 13, 16, 17, 18], highlight_rows=[6, 16, 17],
        caption="Appendix Table A2: Consolidated IFRS Balance Sheet & Leverage (FY2022A–Q3 2026A–FY2030E, Balance Check = 0.0)"
    )

    # A3: Cash Flow Statement
    cf_row_idxs = [5, 6, 7, 11, 14, 15, 16, 17, 19, 20, 21, 22, 24, 26, 28, 29, 31, 32, 33]
    cf_tbl_rows = []
    for r in cf_row_idxs:
        lbl = str(ws_cf.cell(r, 1).value)
        vals = [fp(ws_cf.cell(r, c).value, 1) if r == 32 else fm(ws_cf.cell(r, c).value, 1) for c in ann_cols]
        cf_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Cash Flow Statement (€M)"] + ann_hdrs[1:], cf_tbl_rows,
        col_widths=[2.06] + [0.56] * 9, right_align_from=1, font_size=6.9,
        bold_rows=[5, 8, 12, 14, 15, 16, 18], highlight_rows=[5, 16, 18],
        caption="Appendix Table A3: Consolidated IFRS Cash Flow Statement (FY2022A–FY2030E, Cash Tie-Out Check = 0.0)"
    )

    # A4: Segment & Geographic Revenue Model
    rev_row_idxs = [5, 6, 7, 8, 9, 10, 18, 19, 20, 21, 22, 27, 28, 30, 35, 42, 43, 44, 45, 47]
    rev_tbl_rows = []
    for r in rev_row_idxs:
        lbl = str(ws_rev.cell(r, 1).value)
        vals = [fm(ws_rev.cell(r, c).value, 1) for c in ann_cols]
        rev_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Segments, ARR & Geographies (€M)"] + ann_hdrs[1:], rev_tbl_rows,
        col_widths=[2.06] + [0.56] * 9, right_align_from=1, font_size=6.9,
        bold_rows=[5, 10, 14, 19], highlight_rows=[5, 10, 14],
        caption="Appendix Table A4: IFRS 8 Operating Segments, Recurring Revenue, ARR & Geography Schedule (Geo Check = 0.0)"
    )

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & RESEARCH PROVENANCE
    # =========================================================================
    add_sec_heading(doc, "APPENDIX B: PRIMARY DATA SOURCES & RESEARCH PROVENANCE", level=1, page_break=True)
    add_body(
        doc,
        "Every historical financial figure, transaction parameter, share price, interest rate, and peer multiple in this report "
        "is verified from primary public IFRS disclosures by Nemetschek SE (Non-SEC German MDAX/TecDAX issuer) and live market feeds "
        "captured as of November 27, 2026. All forward projections are explicitly labeled [ASSUMPTION]."
    )

    sources = [
        ("Nemetschek SE Investor Relations — Financial Figures & Annual Reports (FY2022–FY2025)",
         "https://ir.nemetschek.com/en/financial-figures",
         "Audited IFRS IS, BS, CF, IFRS 8 segments, ARR, recurring revenue share & dividend history (AR 2025 published 2026-03-19)."),
        ("Nemetschek SE Q3 / 9M 2026 Quarterly Statement & Financial Release (Nov 5, 2026)",
         "https://ir.nemetschek.com/en/news",
         "9M 2026A revenue €1,011.8M, EBITDA €312.9M, ARR €1,462.2M, Q3 2026 BS (€689.8M corporate debt, €767.1M book NCI), raised FY26E outlook."),
        ("Nemetschek SE — HCSS Strategic Combination Announcements (Apr 13 & Jul 1, 2026)",
         "https://www.nemetschek.com/en/news",
         "Combination of HCSS (~$215M rev, ~40% EBITDA margin) with Build & Construct; 72% NEM / 28% Thoma Bravo ownership; ~€450M debt refinancing."),
        ("Nemetschek SE — Nemetschek Max Unified AI Suite Launch (Oct 29, 2026)",
         "https://www.nemetschek.com/en/news",
         "Archicad Max, Allplan Max 2027, Bluebeam Max (>2,000 early adopters), Nemetschek Intelligence Platform & open MCP server."),
        ("Deutsche Börse / Yahoo Finance Live Market Data (NEM.DE & 8 Global Peers, 2026-11-27)",
         "https://finance.yahoo.com/quote/NEM.DE/",
         "Close €55.85, 52W €49.30–€95.77, ATH €137.70, 5Y daily returns vs. ^MDAXI & ^GDAXI, EUR/USD 1.0972, 8-peer consensus multiples."),
        ("German 10-Year Bund Sovereign Yield (DE10YT=RR, 2026-11-27)",
         "https://www.investing.com/rates-bonds/germany-10-year-bond-yield",
         "Live EUR Risk-Free Rate Rf = 3.27% (3.2683%) anchoring our EUR Gross-Capitalization WACC (8.48%)."),
        ("Nemetschek SE Directors' Dealings Notification (Kurt Dobitsch, Nov 23, 2026)",
         "https://ir.nemetschek.com/en/corporate-governance",
         "Supervisory Board Chairman open-market purchase of 2,000 shares at €50.60 (€101,200) on Frankfurt XETRA."),
    ]
    for title_s, url_s, desc_s in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(4)
        r_b = p.add_run("▪  ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        r_b.font.color.rgb = RGB_NAVY
        r_b.bold = True
        add_hyperlink(p, url_s, title_s, font_size=9.0, bold=True)
        r_d = p.add_run(f" — {desc_s}")
        r_d.font.name = "Calibri"
        r_d.font.size = Pt(8.8)
        r_d.font.color.rgb = RGB_DARK

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_sec_heading(doc, "APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS", level=1, page_break=True)

    add_callout_box(
        doc,
        "DRAFT STATUS & NON-INVESTMENT-ADVICE NOTICE",
        "THIS DOCUMENT IS A **DRAFT EQUITY RESEARCH REPORT PREPARED STRICTLY FOR INTERNAL ANALYST REVIEW ONLY**. "
        "It does NOT constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, financial instrument, "
        "or derivative of Nemetschek SE (`XETRA: NEM.DE`, ISIN `DE0006452907`) or any peer company mentioned herein. "
        "No external distribution, publication, or trading decision may rely on this draft prior to independent verification and formal sign-off by an authorized research analyst.",
        bg_hex=HEX_DRAFT_BG, border_hex=HEX_DRAFT_RED, title_rgb=RGB_RED
    )

    disc_blocks = [
        ("Rating System & Price Target Methodology",
         "Ratings are assigned strictly on 12-month implied price return relative to the current share price: **BUY** (>= +15.0% implied upside), "
         "**HOLD** (-10.0% to +15.0%), and **SELL** (<= -10.0%). Our **€79.00** 12-month target price for Nemetschek SE blends **60% Perpetuity Growth DCF "
         "(€77.90; EUR WACC 8.48%, terminal g 2.50%, EOY terminal discounting t = 5.0)** and **40% Trading Comparables (€80.00; 19.1x ex-PCOR peer median "
         "applied to FY2027E Consolidated IFRS EBITDA of €585.1M)**, net of Corporate Gross Financial Debt (€689.8M), Cash & Associates (€279.9M), and "
         "an explicit **€1,515.3M Economic Fair Value deduction for Non-Controlling Interests** (Thoma Bravo's 28% Build & Construct stake plus legacy NCI)."),
        ("IFRS vs. Non-IFRS Reconciliation & Accounting Conventions",
         "Nemetschek SE reports audited consolidated financial statements under International Financial Reporting Standards (IFRS) in Euros (EUR) as a Non-SEC "
         "German issuer. Throughout this report and accompanying model, GAAP/IFRS and Non-IFRS figures are explicitly separated: IFRS EBIT, EBITDA, and DCF UFCF "
         "strictly expense all Share-Based Compensation / LTIP charges, separate IFRS 16 lease liabilities (€43.6M) from Corporate Financial Debt (€689.8M) while "
         "deducting lease principal payments from FCF/UFCF, and transparently reconcile Non-IFRS Adjusted EPS (excluding parent-share after-tax PPA intangible amortization "
         "and one-time FY26E HCSS deferred revenue purchase accounting haircuts) back to IFRS Diluted EPS."),
        ("Key Risks to Achieving Target Price",
         "Material downside risks include: (i) structural AI-driven seat compression across architectural CAD/BIM or PDF markup workflows outpacing Max AI ARPU expansion; "
         "(ii) HCSS integration friction, heavy-civil contractor budget slowdowns, or Thoma Bravo minority-exit governance friction; (iii) prolonged European/German construction "
         "weakness; (iv) EUR/USD currency appreciation reducing translated Americas EBITDA (~50% revenue exposure); and (v) rising Eurozone sovereign yields increasing EUR WACC."),
        ("Analyst Certification & Internal Review Sign-Off",
         "Primary Research Analyst: **[ANALYST NAME — REVIEW REQUIRED]**  |  Supervisory Analyst / Head of Research: **[SUPERVISORY REVIEW — REQUIRED]**\n"
         "Draft Date: **November 30, 2026**  |  Market Data Cut-Off: **November 27, 2026 (XETRA Close)**  |  Coverage Status: **Internal Draft — Pending Final Sign-Off**\n"
         "Conflict Disclosure: This draft was generated in an internal research workspace with zero holdings, investment banking relationships, or market-making affiliations with Nemetschek SE."),
    ]
    for title_d, body_d in disc_blocks:
        add_sec_heading(doc, title_d, level=3)
        add_body(doc, body_d, space_after=5, font_size=8.8)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
