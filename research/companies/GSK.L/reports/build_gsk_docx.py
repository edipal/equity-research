#!/usr/bin/env python3
"""Assemble institutional Initiating Coverage DOCX report for GSK plc (LSE: GSK.L / NYSE: GSK).

Reads directly from:
  - research/companies/GSK.L/models/GSK.L_Financial_Model_2026-11-30.xlsx (data_only=True)
  - research/companies/GSK.L/thesis.md
  - research/companies/GSK.L/reports/GSK.L_Research_Document_2026-11-30.md
  - research/companies/GSK.L/reports/GSK.L_Valuation_Analysis_2026-11-30.md
  - research/companies/GSK.L/reports/charts/chart_*.png (22 charts at 300 DPI)

Produces:
  - research/companies/GSK.L/reports/GSK.L_Initiation_Report_2026-11-30.docx

Guarantees:
  - Zero raw markdown syntax (#, **, `, pipe tables) anywhere in the DOCX
  - Calibri typography, cohesive #1F4E79 navy / #2E75B6 steel styling, shaded tables
  - Native Word PAGE/NUMPAGES footer fields, TOC field, and clickable external URLs
  - Prominent DRAFT — FOR INTERNAL ANALYST REVIEW ONLY banners and Appendix C Disclosures
"""

import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.opc.constants import RELATIONSHIP_TYPE as RT

# ---------------------------------------------------------------------------
# Paths & Colors
# ---------------------------------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]  # research/companies/GSK.L
MODEL_PATH = ROOT / "models" / "GSK.L_Financial_Model_2026-11-30.xlsx"
THESIS_PATH = ROOT / "thesis.md"
RESEARCH_PATH = ROOT / "reports" / "GSK.L_Research_Document_2026-11-30.md"
VALUATION_PATH = ROOT / "reports" / "GSK.L_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "GSK.L_Initiation_Report_2026-11-30.docx"

HEX_NAVY = "1F4E79"
HEX_STEEL = "2E75B6"
HEX_LIGHT_BLUE = "EBF2F8"
HEX_ZEBRA = "F7F9FC"
HEX_SUBTOTAL = "D9E2F3"
HEX_ALERT_BG = "FCE4D6"
HEX_BORDER = "BFBFBF"
HEX_GREEN_BG = "E2EFDA"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_STEEL = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_GREEN = RGBColor(0x1E, 0x6B, 0x2B)
RGB_RED = RGBColor(0xA6, 0x1C, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# Low-level XML Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:shd"):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_hex=HEX_BORDER):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_box_borders(table, border_hex=HEX_NAVY):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="8" w:space="0" w:color="{border_hex}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    trPr.append(tblHeader)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    trPr.append(cantSplit)


def set_para_bottom_border(para, color_hex=HEX_NAVY, sz="8"):
    pPr = para._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="2" w:color="{color_hex}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_field(para, field_text, font_size=8.0, color=RGB_MUTED):
    run = para.add_run()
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


def add_hyperlink(para, url, display_text, font_size=9.2, color_hex="1155CC"):
    part = para.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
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
    txt = OxmlElement("w:t")
    txt.text = display_text
    new_run.append(txt)
    hyperlink.append(new_run)
    para._p.append(hyperlink)


# ---------------------------------------------------------------------------
# Inline Markdown Parser (ZERO raw **, *, `, or [text](url) leakage!)
# ---------------------------------------------------------------------------
TOKEN_RE = re.compile(
    r'(\[([^\]]+)\]\((https?://[^\)]+)\)'   # [label](url)
    r'|\*\*([^*]+?)\*\*'                    # **bold**
    r'|\*([^*]+?)\*'                        # *italic*
    r'|`([^`]+?)`)'                         # `code`
)


def strip_md_plain(text):
    """Strip markdown tokens cleanly for headings/cells where plain styled text is desired."""
    t = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1', text)
    t = re.sub(r'\*\*([^*]+?)\*\*', r'\1', t)
    t = re.sub(r'\*([^*]+?)\*', r'\1', t)
    t = re.sub(r'`([^`]+?)`', r'\1', t)
    t = t.replace("**", "").replace("`", "")
    return t.strip()


def add_formatted_runs(para, text, font_size=9.5, base_color=RGB_DARK, base_bold=False, base_italic=False):
    """Render inline markdown bold, italic, code, and clickable hyperlinks into native docx runs."""
    # Guard against accidental unbalanced markdown characters
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()].replace("**", "").replace("`", "")
            r = para.add_run(chunk)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        if m.group(2) is not None and m.group(3) is not None:
            # Hyperlink [label](url)
            add_hyperlink(para, m.group(3), strip_md_plain(m.group(2)), font_size=font_size)
        elif m.group(4) is not None:
            # **bold**
            inner = strip_md_plain(m.group(4))
            r = para.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif m.group(5) is not None:
            # *italic*
            inner = strip_md_plain(m.group(5))
            r = para.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        elif m.group(6) is not None:
            # `inline` -> clean bold/steel without backticks
            inner = m.group(6)
            r = para.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("`", "")
        r = para.add_run(tail)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


# ---------------------------------------------------------------------------
# Document Builders (Headings, Tables, Charts, Markdown Sections)
# ---------------------------------------------------------------------------
def add_h1(doc, title, page_break=False):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    set_para_bottom_border(p, HEX_NAVY, sz="8")
    return p


def add_h2(doc, title):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(11.0)
    r.font.bold = True
    r.font.color.rgb = RGB_STEEL
    return p


def add_h3(doc, title):
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(strip_md_plain(title))
    r.font.name = "Calibri"
    r.font.size = Pt(10.0)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_body_p(doc, text, space_after=4, font_size=9.5, italic=False, color=RGB_DARK):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_formatted_runs(p, text, font_size=font_size, base_color=color, base_italic=italic)
    return p


def add_bullet_p(doc, text, bullet_char="▪", font_size=9.3):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(f"{bullet_char}  ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, font_size=font_size, base_color=RGB_DARK)
    return p


def add_styled_table(doc, headers, rows, col_widths=None, right_align_from=1,
                     highlight_rows=None, font_size=8.0, source_note=None):
    highlight_rows = highlight_rows or set()
    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    set_repeat_header(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_md_plain(str(h)))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        first_txt = strip_md_plain(str(row_data[0])) if row_data else ""
        if not is_hl and any(k in first_txt.upper() for k in ("TOTAL ", "BLENDED ", "HEADLINE ", "PROBABILITY-WEIGHTED", "MEDIAN", "GSK PLC", "UNLEVERED FREE CASH FLOW", "IMPLIED SHARE PRICE", "NET CASH INFLOW", "OPERATING PROFIT", "CORE OPERATING PROFIT")):
            is_hl = True
        bg = HEX_SUBTOTAL if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j in range(ncols):
            val_str = strip_md_plain(str(row_data[j])) if j < len(row_data) else ""
            cell = row.cells[j]
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val_str)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hl or (j == 0 and "**" in str(row_data[0]))
            r.font.color.rgb = RGB_NAVY if is_hl else RGB_DARK

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        r = ps.add_run(f"Source: {source_note}")
        r.font.name = "Calibri"
        r.font.size = Pt(7.5)
        r.font.italic = True
        r.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_chart(doc, filename, fig_num, caption, width_in=6.35):
    img_path = CHART_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(7)
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.3)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"
    r2.font.size = Pt(8.3)
    r2.font.italic = True
    r2.font.color.rgb = RGB_MUTED


def render_markdown_block(doc, md_text, heading_offset=1, skip_h1=True,
                          skip_sections=None, chart_hooks=None, fig_counter=None):
    """Parse markdown text cleanly into native DOCX headings, paragraphs, bullets, and tables.

    chart_hooks: dict mapping substring of heading -> list of (filename, caption) to insert right after section/heading.
    """
    skip_sections = skip_sections or set()
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    in_skip = False
    pending_charts = []

    def flush_charts():
        nonlocal pending_charts
        while pending_charts:
            fn, cap = pending_charts.pop(0)
            fig_counter[0] += 1
            add_chart(doc, fn, fig_counter[0], cap)

    while i < len(lines):
        raw = lines[i].rstrip()
        stripped = raw.strip()

        # Skip horizontal rules or repeated DRAFT banner lines inside imported md
        if stripped in ("---", "***", "___") or stripped.startswith("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY"):
            i += 1
            continue

        # Headings
        if stripped.startswith("#"):
            m = re.match(r'^(#{1,4})\s+(.*)$', stripped)
            if m:
                lvl = len(m.group(1))
                htext = strip_md_plain(m.group(2))
                if lvl == 1 and skip_h1:
                    i += 1
                    continue
                # Flush any charts queued from the previous subsection before starting next heading
                flush_charts()
                # Check skip_sections
                if lvl == 2:
                    in_skip = any(sk.lower() in htext.lower() for sk in skip_sections)
                if in_skip:
                    i += 1
                    continue

                eff_lvl = lvl + heading_offset - 1
                if eff_lvl <= 1:
                    add_h1(doc, htext)
                elif eff_lvl == 2:
                    add_h2(doc, htext)
                else:
                    add_h3(doc, htext)

                # Queue charts hooked to this heading
                for hk, clist in chart_hooks.items():
                    if hk.lower() in htext.lower():
                        pending_charts.extend(clist)
                i += 1
                continue

        if in_skip:
            i += 1
            continue

        # Blank line
        if not stripped:
            i += 1
            continue

        # Markdown Table
        if stripped.startswith("|") and i + 1 < len(lines) and re.match(r'^\|\s*[:\-| ]+\|$', lines[i + 1].strip()):
            hdr_cells = [c.strip() for c in stripped.strip("|").split("|")]
            align_cells = [c.strip() for c in lines[i + 1].strip().strip("|").split("|")]
            i += 2
            tbl_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                row_c = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                tbl_rows.append(row_c)
                i += 1
            # Detect first right-aligned column
            right_from = len(hdr_cells)
            for idx_a, ac in enumerate(align_cells):
                if ac.endswith(":") and not ac.startswith(":"):
                    right_from = min(right_from, idx_a)
            if right_from == len(hdr_cells):
                right_from = 1 if len(hdr_cells) > 2 else len(hdr_cells)
            # Compute proportional widths summing to 7.05 inches
            n = len(hdr_cells)
            if n == 2:
                cw = [2.2, 4.85]
            elif n == 3:
                cw = [1.8, 2.0, 3.25]
            elif n == 4:
                cw = [1.85, 1.3, 1.3, 2.6]
            elif n == 5:
                cw = [1.75, 1.15, 1.15, 1.15, 1.85]
            elif n == 6:
                cw = [1.75, 0.95, 0.95, 0.95, 0.95, 1.50]
            else:
                first_w = 1.95
                rem = (7.05 - first_w) / max(n - 1, 1)
                cw = [first_w] + [rem] * (n - 1)
            fsize = 7.8 if n <= 6 else 7.1
            add_styled_table(doc, hdr_cells, tbl_rows, col_widths=cw, right_align_from=right_from, font_size=fsize)
            continue

        # Bullet / Numbered list
        bm = re.match(r'^[-*]\s+(.*)$', stripped)
        nm = re.match(r'^(\d+)\.\s+(.*)$', stripped)
        if bm:
            add_bullet_p(doc, bm.group(1), bullet_char="▪")
            i += 1
            continue
        if nm:
            add_bullet_p(doc, nm.group(2), bullet_char=f"{nm.group(1)}.")
            i += 1
            continue

        # Italic caption/source line (*Source:...*)
        if stripped.startswith("*") and stripped.endswith("*") and not stripped.startswith("**"):
            add_body_p(doc, stripped.strip("*"), space_after=5, font_size=8.0, italic=True, color=RGB_MUTED)
            i += 1
            continue

        # Skip metadata header lines at very top of research/valuation md
        if any(stripped.startswith(pref) for pref in ("**Date:**", "**Prepared for Review", "**Ticker", "**Exchange", "**Investment Rating:**", "**Current Price", "**12-Month Target", "**Implied 12-Month", "**52-Week Trading", "**Capitalization", "**Companion Model", "**Primary Filings")):
            i += 1
            continue

        # Normal paragraph (join contiguous non-blank plain lines)
        para_buf = [stripped]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (not nxt or nxt.startswith("#") or nxt.startswith("|") or
                nxt.startswith("- ") or nxt.startswith("* ") or re.match(r'^\d+\.\s+', nxt) or
                nxt in ("---", "***")):
                break
            para_buf.append(nxt)
            i += 1
        add_body_p(doc, " ".join(para_buf))

    flush_charts()


# ---------------------------------------------------------------------------
# Load Cached Workbook Data
# ---------------------------------------------------------------------------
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


def fmt_m(v):
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_gbp(v, dec=2):
    if v is None:
        return "—"
    return f"£{float(v):.{dec}f}"


def fmt_x(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v):.{dec}f}x"


# ---------------------------------------------------------------------------
# Build Institutional DOCX Document
# ---------------------------------------------------------------------------
doc = Document()

# Page setup (US Letter, 0.70" margins)
for sec in doc.sections:
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.62)
    sec.bottom_margin = Inches(0.62)
    sec.left_margin = Inches(0.70)
    sec.right_margin = Inches(0.70)
    sec.different_first_page_header_footer = True

# Base Normal style
normal_style = doc.styles["Normal"]
normal_style.font.name = "Calibri"
normal_style.font.size = Pt(9.5)
normal_style.font.color.rgb = RGB_DARK

# Running Header (Pages 2+)
hdr = doc.sections[0].header
hp = hdr.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
hp.paragraph_format.space_after = Pt(2)
hr1 = hp.add_run("GSK plc (LSE: GSK.L / NYSE: GSK) — Initiating Coverage")
hr1.font.name = "Calibri"
hr1.font.size = Pt(8.0)
hr1.font.bold = True
hr1.font.color.rgb = RGB_NAVY
hr2 = hp.add_run("          |          DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
hr2.font.name = "Calibri"
hr2.font.size = Pt(7.8)
hr2.font.bold = True
hr2.font.color.rgb = RGB_RED
set_para_bottom_border(hp, HEX_NAVY, sz="4")

# Running Footer (Pages 2+ AND Page 1)
for ftr in (doc.sections[0].footer, doc.sections[0].first_page_footer):
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  2026-11-30          Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(7.6)
    fr1.font.color.rgb = RGB_MUTED
    add_field(fp, "PAGE", font_size=7.6)
    fr2 = fp.add_run(" of ")
    fr2.font.name = "Calibri"
    fr2.font.size = Pt(7.6)
    fr2.font.color.rgb = RGB_MUTED
    add_field(fp, "NUMPAGES", font_size=7.6)

# ===========================================================================
# PAGE 1: INSTITUTIONAL SELL-SIDE FRONT PAGE (INITIATING COVERAGE)
# ===========================================================================
# Top Draft Alert Banner
t_draft = doc.add_table(rows=1, cols=1)
t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
t_draft.autofit = False
c_d = t_draft.rows[0].cells[0]
c_d.width = Inches(7.1)
set_cell_shading(c_d, HEX_ALERT_BG)
set_cell_margins(c_d, top=35, bottom=35, left=80, right=80)
pd_p = c_d.paragraphs[0]
pd_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
pd_p.paragraph_format.space_after = Pt(0)
rd = pd_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR REVIEW BY: [ANALYST NAME — REVIEW REQUIRED]")
rd.font.name = "Calibri"
rd.font.size = Pt(8.0)
rd.font.bold = True
rd.font.color.rgb = RGB_RED

# Masthead Banner
t_mast = doc.add_table(rows=1, cols=2)
t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
t_mast.autofit = False
cm1, cm2 = t_mast.rows[0].cells
cm1.width, cm2.width = Inches(4.5), Inches(2.6)
for c in (cm1, cm2):
    set_cell_shading(c, HEX_NAVY)
    set_cell_margins(c, top=75, bottom=75, left=95, right=95)
pm1 = cm1.paragraphs[0]
pm1.paragraph_format.space_after = Pt(1)
rm1 = pm1.add_run("EQUITY RESEARCH  |  INITIATING COVERAGE\n")
rm1.font.name = "Calibri"; rm1.font.size = Pt(8.5); rm1.font.bold = True; rm1.font.color.rgb = RGBColor(0xB4, 0xC6, 0xE7)
rm2 = pm1.add_run("GSK plc  (LSE: GSK.L  |  NYSE: GSK)")
rm2.font.name = "Calibri"; rm2.font.size = Pt(16.0); rm2.font.bold = True; rm2.font.color.rgb = RGB_WHITE

pm2 = cm2.paragraphs[0]
pm2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
pm2.paragraph_format.space_after = Pt(0)
rm3 = pm2.add_run("Global Biopharmaceuticals\nReport Date: 30 November 2026\nMarket Anchor: 27 November 2026")
rm3.font.name = "Calibri"; rm3.font.size = Pt(8.5); rm3.font.color.rgb = RGB_WHITE

# Rating & Target Callout Grid (3x3 structured snapshot)
t_box = doc.add_table(rows=3, cols=3)
t_box.alignment = WD_TABLE_ALIGNMENT.CENTER
t_box.autofit = False
set_box_borders(t_box, HEX_NAVY)
box_data = [
    [("INVESTMENT RATING", "BUY", RGB_GREEN, True),
     ("12-MONTH TARGET PRICE", "£24.00  (2,400p  |  $62.91 ADR)", RGB_NAVY, True),
     ("IMPLIED 12M RETURN", "+23.6% Price  |  +27.2% Total", RGB_GREEN, True)],
    [("CURRENT PRICE (2026-11-27)", "£19.43  (1,942.5p  |  $50.95 ADR)", RGB_DARK, False),
     ("52-WEEK TRADING RANGE", "£16.90 – £22.82  (1,690p – 2,282p)", RGB_DARK, False),
     ("FY2026E DIVIDEND YIELD", "3.6%  (70.0p / £0.70 Guided DPS)", RGB_DARK, False)],
    [("DILUTED MARKET CAP", "£79.12B  ($103.70B | 4,073M sh)", RGB_DARK, False),
     ("ECONOMIC ENTERPRISE VALUE", "£108.28B  (incl. £9.28B ViiV NCI/CCL)", RGB_DARK, False),
     ("SCENARIO RANGE (BEAR / BULL)", "£16.30 (-16.1%)  /  £31.60 (+62.7%)", RGB_DARK, False)],
]
for r_idx, row_items in enumerate(box_data):
    row = t_box.rows[r_idx]
    prevent_row_split(row)
    for c_idx, (lbl, val, col_rgb, is_hi) in enumerate(row_items):
        cell = row.cells[c_idx]
        cell.width = Inches(2.366)
        set_cell_shading(cell, HEX_LIGHT_BLUE if r_idx == 0 else "FFFFFF")
        set_cell_margins(cell, top=42, bottom=42, left=75, right=75)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        rl = p.add_run(lbl + "\n")
        rl.font.name = "Calibri"; rl.font.size = Pt(7.0); rl.font.bold = True; rl.font.color.rgb = RGB_MUTED
        rv = p.add_run(val)
        rv.font.name = "Calibri"; rv.font.size = Pt(10.5 if is_hi else 8.8); rv.font.bold = True; rv.font.color.rgb = col_rgb

# Subtitle Headline
p_sub = doc.add_paragraph()
p_sub.paragraph_format.space_before = Pt(4)
p_sub.paragraph_format.space_after = Pt(2)
rs = p_sub.add_run("Mispriced DTG Cliff Masks Five Specialty Launches & Rapid Deleveraging; Initiate at BUY (£24.00 / 2,400p)")
rs.font.name = "Calibri"; rs.font.size = Pt(9.8); rs.font.bold = True; rs.font.color.rgb = RGB_NAVY

# 4 Quantified Executive Callout Bullets (concise 2-line max for crisp single-page cover)
exec_bullets = [
    "**Deep Discount to Peers:** At £19.43 (1,942.5p), GSK trades at 9.2x Economic EV/LTM Core EBITDA (after deducting £23.7B gross debt, £6.6B CCLs & £2.7B ViiV NCI) and 10.2x FY27E Core P/E — a ~36% discount to global biopharma peers (14.4x / 16.0x).",
    "**Specialty Bridges the 2028–2030 DTG Cliff:** Specialty Medicines expands from £13.47B (41% of FY25A) to £21.41B (55% of FY30E, +9.7% CAGR), led by five 2025–2026 launches (Jideytro, Nelkarmi, Hibsago, Exdensur, Blenrep) and LAI HIV (£1.84B → £5.00B).",
    "**Margin Expansion & Rapid Deleveraging:** The £1.9B Accelerate Growth programme lifts Core OP Margin from 29.9% to 32.5% by FY30E while sustaining ~21% R&D intensity. Standard FCF reaches £10.1B, cutting Net Debt/Core EBITDA from 1.77x (Q3 26) to 0.48x.",
    "**Tight Valuation Convergence:** Our £24.00 (2,400p | $62.91 ADR) target blends DCF Perpetuity (£25.56, 40%), DCF Exit (£23.86, 20%), EV/EBITDA Comps (£23.13, 20%), and Forward P/E Comps (£21.94, 20%), matching our £23.98 scenario EV with a 3.6% yield.",
]
for eb in exec_bullets:
    bp = add_bullet_p(doc, eb, bullet_char="■", font_size=8.0)
    bp.paragraph_format.space_after = Pt(1.5)
    bp.paragraph_format.line_spacing = 1.06

# Figure 1 on Page 1
fig_counter = [1]
p_img1 = doc.add_paragraph()
p_img1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_img1.paragraph_format.space_before = Pt(1)
p_img1.paragraph_format.space_after = Pt(1)
p_img1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))
p_c1 = doc.add_paragraph()
p_c1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p_c1.paragraph_format.space_after = Pt(3)
rc1 = p_c1.add_run("Figure 1: GSK plc (LSE: GSK.L) 2-Year Share Price Performance vs. FTSE 100 & AstraZeneca (Anchor: 2026-11-27)")
rc1.font.name = "Calibri"; rc1.font.size = Pt(7.4); rc1.font.italic = True; rc1.font.color.rgb = RGB_MUTED

# Page 1 Key Financial & Valuation Summary Table (FY23A–FY27E, compact single-line rows)
p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
p1_hdr = ["Summary Financials (£m, except per-share & x)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
p1_rows = [
    ["Total Consolidated Revenue (£m)", *[fmt_m(ws_is.cell(6, c).value) for c in p1_cols]],
    ["  YoY Revenue Growth (%)", *[fmt_pct(ws_is.cell(7, c).value) for c in p1_cols]],
    ["Core Operating Profit (Non-IFRS, £m)", *[fmt_m(ws_is.cell(37, c).value) for c in p1_cols]],
    ["  Core Operating Margin (%)", *[fmt_pct(ws_is.cell(38, c).value) for c in p1_cols]],
    ["IFRS Operating Profit / EBIT (SBC Exp., £m)", *[fmt_m(ws_is.cell(15, c).value) for c in p1_cols]],
    ["Core Diluted EPS (£ / share | GBp)", *[f"£{float(ws_is.cell(42, c).value):.2f} ({float(ws_is.cell(43, c).value):.0f}p)" for c in p1_cols]],
    ["Dividend Per Share (GBp pence)", *[f"{float(ws_cf.cell(36, c).value)*100:.0f}p" for c in p1_cols]],
    ["Standard Free Cash Flow (CFO − PP&E, £m)", *[fmt_m(ws_cf.cell(20, c).value) for c in p1_cols]],
    ["Reported Net Debt / Core EBITDA (x)", *[fmt_x(ws_bs.cell(54, c).value, 2) for c in p1_cols]],
    ["Implied Core P/E at £19.43 Spot (x)", *[fmt_x(19.425 / float(ws_is.cell(42, c).value), 1) for c in p1_cols]],
]
p1_tbl = add_styled_table(doc, p1_hdr, p1_rows, col_widths=[2.65, 0.89, 0.89, 0.89, 0.89, 0.89],
                 right_align_from=1, highlight_rows={0, 2, 5}, font_size=7.2,
                 source_note="GSK Form 20-F (FY2023–FY2025), Q3 2026 Form 6-K & Internal Financial Model [ASSUMPTION].")
for row in p1_tbl.rows:
    for cell in row.cells:
        set_cell_margins(cell, top=22, bottom=22, left=55, right=55)

# ===========================================================================
# PAGE 2: TABLE OF CONTENTS
# ===========================================================================
add_h1(doc, "TABLE OF CONTENTS", page_break=True)

p_toc = doc.add_paragraph()
p_toc.paragraph_format.space_after = Pt(4)
r_tn = p_toc.add_run("Automated Word Table of Contents (Right-click -> Update Field in Microsoft Word to refresh dynamic page numbers):")
r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.2); r_tn.font.italic = True; r_tn.font.color.rgb = RGB_MUTED

p_fld = doc.add_paragraph()
p_fld.paragraph_format.space_after = Pt(8)
add_field(p_fld, 'TOC \\o "1-3" \\h \\z \\u', font_size=9.0, color=RGB_DARK)

toc_rows = [
    ["Cover Page", "Executive Summary, Investment Rating (BUY — £24.00 / 2,400p), Stock Chart & Financial Snapshot"],
    ["Section 1", "Investment Thesis, Five Core Pillars & Key Disconfirming Evidence"],
    ["Section 2", "Company 101 — Business Model, History, Governance, Specialty/Vaccines/GenMed Portfolio & Pipeline"],
    ["Section 3", "Industry Overview, US IRA & Tariff Dynamics, Competitive Landscape, TAM & Comprehensive Risks"],
    ["Section 4", "Financial Analysis, Integrated 3-Statement Model (FY2022A–FY2030E) & Bear/Base/Bull Scenarios"],
    ["Section 5", "Valuation Analysis — GBP WACC (8.49%), DCF, 5×5 Sensitivities, 10-Peer Comps & Football Field"],
    ["Section 6", "Dated 12–24 Month Catalysts, Kill Switches & Thesis Monitoring Checklist"],
    ["Appendix A", "Extended 9-Year Financial Model Schedules (Revenue, Income Statement, Cash Flow & Balance Sheet)"],
    ["Appendix B", "Data Sources, SEC EDGAR Form 20-F / 6-K Citations & Primary Reference Hyperlinks"],
    ["Appendix C", "Important Disclosures, Non-IFRS Reconciliation Basis & Draft Analyst Disclaimers"],
]
add_styled_table(doc, ["Section", "Report Contents & Analytical Scope"], toc_rows,
                 col_widths=[1.25, 5.85], right_align_from=99, font_size=8.6)

# ===========================================================================
# SECTION 1: INVESTMENT THESIS & KEY RISKS (from thesis.md)
# ===========================================================================
add_h1(doc, "1. INVESTMENT THESIS & DISCONFIRMING EVIDENCE", page_break=True)
thesis_md = THESIS_PATH.read_text(encoding="utf-8")
render_markdown_block(
    doc, thesis_md, heading_offset=2, skip_h1=True,
    skip_sections={"THESIS MONITORING CHECKLIST"},
    chart_hooks={
        "FIVE CORE THESIS PILLARS": [
            ("chart_06_hiv_dtg_cliff_vs_lai_bridge.png", "ViiV Healthcare HIV Transition: Oral Dolutegravir LOE Cliff vs. Long-Acting Injectable Crossover (FY2022A–FY2030E)"),
            ("chart_09_specialty_mix_shift_donut.png", "Portfolio Mix Transformation: Higher-Margin Specialty Medicines Expands from 38% to 55% of Group Sales"),
        ],
    },
    fig_counter=fig_counter
)

# ===========================================================================
# SECTION 2 & 3: COMPANY 101, INDUSTRY, COMPETITIVE LANDSCAPE & RISKS (Task 1)
# ===========================================================================
research_md = RESEARCH_PATH.read_text(encoding="utf-8")
# Split Task 1 cleanly into Sections 1-5 (Company 101), Sections 6-9 (Industry/Comp/TAM/Risks), and Section 10 (References)
m_sec6 = re.search(r'^## 6\. INDUSTRY OVERVIEW', research_md, flags=re.M)
m_sec10 = re.search(r'^## 10\. DATA SOURCES', research_md, flags=re.M)
part_company = research_md[:m_sec6.start()]
part_industry = research_md[m_sec6.start():m_sec10.start()]
part_refs = research_md[m_sec10.start():]

add_h1(doc, "2. COMPANY 101 — BUSINESS OVERVIEW, GOVERNANCE, PORTFOLIO & PIPELINE", page_break=True)
render_markdown_block(
    doc, part_company, heading_offset=2, skip_h1=True,
    skip_sections={"TABLE OF CONTENTS"},
    chart_hooks={
        "Business Model & Commercial Segment Architecture": [
            ("chart_03_revenue_by_product_stacked_area.png", "Consolidated Commercial Revenue by Operating Segment (FY2022A–FY2030E, £ Billions)"),
        ],
        "Geographic Footprint & Capitalization Snapshot": [
            ("chart_04_revenue_by_geography_stacked_bar.png", "Geographic Revenue Breakdown Reconciled 0.00 to Consolidated Turnover (FY2022A–FY2030E)"),
        ],
        "Specialty Medicines Portfolio": [
            ("chart_05_specialty_medicines_mix.png", "Specialty Medicines Sub-Franchises: Oncology, RI&I, Hepatology & HIV Long-Acting Injectables"),
        ],
        "Vaccines & General Medicines Portfolio": [
            ("chart_07_vaccines_portfolio_evolution.png", "Vaccines Portfolio Stabilization After U.S. ACIP RSV Normalization (FY2022A–FY2030E)"),
            ("chart_08_general_medicines_trajectory.png", "General Medicines Managed Runoff Buffered by Trelegy Ellipta (FY2022A–FY2030E)"),
        ],
    },
    fig_counter=fig_counter
)

add_h1(doc, "3. INDUSTRY OVERVIEW, COMPETITIVE LANDSCAPE, TAM & RISK ASSESSMENT", page_break=True)
render_markdown_block(doc, part_industry, heading_offset=2, skip_h1=True, fig_counter=fig_counter)

# ===========================================================================
# SECTION 4: FINANCIAL ANALYSIS, 3-STATEMENT MODEL & SCENARIOS
# ===========================================================================
add_h1(doc, "4. FINANCIAL ANALYSIS, 3-STATEMENT MODEL & SCENARIO PROJECTIONS", page_break=True)

add_body_p(
    doc,
    "Our integrated 9-tab IFRS financial model (GSK.L_Financial_Model_2026-11-30.xlsx; 1,496 live Excel formulas, zero errors) models GSK natively in GBP millions (£m) across four audited fiscal years (FY2022A–FY2025A per SEC Form 20-F), LTM 9M 2026A (Q3 2026 Form 6-K), and five explicit forecast years (FY2026E–FY2030E). Every commercial sub-segment and geographic line reconciles 0.00 to consolidated IFRS turnover, the Balance Sheet balances 0.00 across Bear, Base, and Bull cases, and Stock-Based Compensation (£374M FY25A; ~1.15% of revenue) is strictly expensed inside both IFRS EBIT and DCF Unlevered Free Cash Flow."
)

# 4.1 Revenue Trajectory & Mix
add_h2(doc, "4.1 Revenue Growth Architecture & Segment Reconciliation")
add_body_p(
    doc,
    "In our Base Case, consolidated revenue expands from £32,667M in FY2025A to £33,972M in FY2026E (+4.0%, matching management's 3%–5% guidance) and £39,244M by FY2030E (+3.7% 5Y CAGR), tracking squarely toward CEO Luke Miels' >£40B 2031 sales ambition despite modeling a steep -26% / -36% / -28% cumulative erosion in oral Dolutegravir sales across FY2028E–FY2030E (£5.65B in FY25A → £1.91B by FY30E). Specialty Medicines compounds at +9.7% annually (£13.47B → £21.41B), lifting its mix share from 41.2% to 54.5%."
)
fig_counter[0] += 1
add_chart(doc, "chart_02_total_revenue_trajectory.png", fig_counter[0],
          "Consolidated IFRS Revenue Trajectory & YoY Growth Through the 2028–2030 DTG Patent Cliff (FY2022A–FY2030E)")

# Summary Segment Table (FY24A–FY30E)
fcols = [4, 5, 7, 8, 9, 10, 11]  # FY24A, FY25A, FY26E, FY27E, FY28E, FY29E, FY30E
f_hdrs = ["Revenue Segment / Franchise (£m)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
rev_tbl_rows = [
    ["HIV — Oral Dolutegravir (Dovato/Triumeq/Tivicay)", *[fmt_m(ws_rev.cell(6, c).value) for c in fcols]],
    ["HIV — Long-Acting Injectables (Cabenuva/Apretude)", *[fmt_m(ws_rev.cell(7, c).value) for c in fcols]],
    ["HIV — Other Mature HIV", *[fmt_m(ws_rev.cell(8, c).value) for c in fcols]],
    ["RI&I (Nucala, Benlysta, Exdensur)", *[fmt_m(ws_rev.cell(10, c).value) for c in fcols]],
    ["Oncology (Jemperli, Ojjaara, Blenrep, Nuvalent)", *[fmt_m(ws_rev.cell(11, c).value) for c in fcols]],
    ["Hepatology & New Launches (Hibsago HepB)", *[fmt_m(ws_rev.cell(12, c).value) for c in fcols]],
    ["Total Specialty Medicines", *[fmt_m(ws_rev.cell(14, c).value) for c in fcols]],
    ["Total Vaccines (Shingrix, Meningitis, Arexvy)", *[fmt_m(ws_rev.cell(22, c).value) for c in fcols]],
    ["Total General Medicines (Trelegy, Mature)", *[fmt_m(ws_rev.cell(27, c).value) for c in fcols]],
    ["TOTAL CONSOLIDATED TURNOVER (IFRS)", *[fmt_m(ws_rev.cell(30, c).value) for c in fcols]],
    ["  YoY Revenue Growth (%)", *[fmt_pct(ws_rev.cell(31, c).value) for c in fcols]],
]
add_styled_table(doc, f_hdrs, rev_tbl_rows, col_widths=[2.65, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
                 right_align_from=1, highlight_rows={6, 9}, font_size=7.4,
                 source_note="GSK Form 20-F (FY2024–FY2025) & Internal Revenue Model (Revenue Model tab) [ASSUMPTION].")

# 4.2 Profitability, GAAP vs Non-IFRS Core Bridge & OpEx Leverage
add_h2(doc, "4.2 Profitability, GAAP/IFRS vs. Non-IFRS Core Bridge & Operating Leverage")
add_body_p(
    doc,
    "We maintain strict analytical separation between Total IFRS Operating Profit and GSK's Non-IFRS Core Operating Profit guidance basis. Following the 2024 Zantac settlement (£1.8B provision) and Q3 2026 R&D intangible asset impairments (£1,659M in 9M 2026) plus Accelerate Growth restructuring charges (£950M FY26E / £850M FY27E), IFRS EBIT normalizes cleanly from £6,630M (19.5% margin) in FY26E to £11,104M (28.3% margin) in FY30E. On a Non-IFRS Core basis, Specialty mix uplift (-130 bps Core COGS) and £1.9B of targeted SG&A efficiencies (-210 bps Core SG&A) absorb sustained ~21% Core R&D reinvestment, lifting Core Operating Margin from 29.9% (FY25A) to 32.5% (FY30E) and compounding Core Diluted EPS at +6.6% annually (£1.69 → £2.33)."
)

is_tbl_rows = [
    ["Turnover (Consolidated Revenue)", *[fmt_m(ws_is.cell(6, c).value) for c in fcols]],
    ["Gross Profit (IFRS)", *[fmt_m(ws_is.cell(9, c).value) for c in fcols]],
    ["  IFRS Gross Margin (%)", *[fmt_pct(ws_is.cell(10, c).value) for c in fcols]],
    ["Selling, General & Admin (IFRS)", *[fmt_m(ws_is.cell(11, c).value) for c in fcols]],
    ["Research & Development (IFRS)", *[fmt_m(ws_is.cell(12, c).value) for c in fcols]],
    ["Royalty & Other Operating Income", *[fmt_m((ws_is.cell(13, c).value or 0) + (ws_is.cell(14, c).value or 0)) for c in fcols]],
    ["Operating Profit — IFRS (EBIT, SBC Exp.)", *[fmt_m(ws_is.cell(15, c).value) for c in fcols]],
    ["  IFRS Operating Margin (%)", *[fmt_pct(ws_is.cell(16, c).value) for c in fcols]],
    ["Total Adjusting Items (Amort/Impair/Restr)", *[fmt_m(ws_is.cell(36, c).value) for c in fcols]],
    ["Core Operating Profit (Non-IFRS)", *[fmt_m(ws_is.cell(37, c).value) for c in fcols]],
    ["  Core Operating Margin (%)", *[fmt_pct(ws_is.cell(38, c).value) for c in fcols]],
    ["IFRS EBITDA (SBC Expensed)", *[fmt_m(ws_is.cell(34, c).value) for c in fcols]],
    ["Core EBITDA (Non-IFRS)", *[fmt_m(ws_is.cell(39, c).value) for c in fcols]],
    ["Net Income Attributable to Shareholders (IFRS)", *[fmt_m(ws_is.cell(25, c).value) for c in fcols]],
    ["Core Net Income Attributable (Non-IFRS)", *[fmt_m(ws_is.cell(41, c).value) for c in fcols]],
    ["IFRS Diluted EPS (£ / share)", *[fmt_gbp(ws_is.cell(29, c).value) for c in fcols]],
    ["Core Diluted EPS (£ / share)", *[fmt_gbp(ws_is.cell(42, c).value) for c in fcols]],
    ["  Core Diluted EPS (GBp pence)", *[f"{float(ws_is.cell(43, c).value):.1f}p" for c in fcols]],
]
add_styled_table(doc, ["Income Statement Summary (£m, Base Case)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                 is_tbl_rows, col_widths=[2.65, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
                 right_align_from=1, highlight_rows={0, 6, 9, 12, 16}, font_size=7.3,
                 source_note="GSK Form 20-F (FY2024–FY2025) & Internal Model (Income Statement tab) [ASSUMPTION].")

for fn, cap in [
    ("chart_10_gross_and_operating_margins.png", "IFRS Gross Margin, Core EBITDA Margin, Core Operating Margin & IFRS EBIT Margin Progression (FY2022A–FY2030E)"),
    ("chart_11_core_vs_ifrs_bridge_2025_2026.png", "Non-IFRS Core Operating Profit to IFRS Operating Profit Reconciliation Bridge (FY2025A & FY2026E)"),
    ("chart_12_opex_leverage_profile.png", "Operating Cost Leverage: Accelerate Growth SG&A Discipline Funds ~21% Core R&D Reinvestment"),
    ("chart_13_eps_trajectory_core_vs_ifrs.png", "Core Diluted EPS vs. IFRS Diluted EPS Progression (£/share, FY2022A–FY2030E)"),
]:
    fig_counter[0] += 1
    add_chart(doc, fn, fig_counter[0], cap)

# 4.3 Cash Flow, Post-Nuvalent Deleveraging & Capital Allocation
add_h2(doc, "4.3 Cash Flow Generation, Balance Sheet Deleveraging & Capital Allocation")
add_body_p(
    doc,
    "Following the $10.8B (£8.2B net cash) Nuvalent acquisition closed on 15 July 2026 plus RAPT and 35Pharma bolt-ons, GSK's Q3 2026 Reported Net Debt increased temporarily to £20,739M (1.77x LTM Core EBITDA; 2.56x including £6,629M CCLs and £2,654M ViiV NCI). Crucially, GSK's high-conversion operating cash flow (rising from £7,741M in FY25A to £11,697M in FY30E as Shionogi contingent consideration outflows step down post-DTG LOE) drives rapid organic deleveraging: Reported Net Debt falls from £20.43B (1.71x) at FY26E year-end to £6.90B (0.48x) by FY30E even while funding a progressive dividend (70p FY26E → 82p FY30E), recurring pipeline licensing CapEx (~4.0%–4.2% of revenue), and resumed share buybacks (£500M–£1,000M/yr from FY28E)."
)

cf_tbl_rows = [
    ["Operating Cash Flow (CFO)", *[fmt_m(ws_cf.cell(13, c).value) for c in fcols]],
    ["PP&E Capital Expenditure", *[fmt_m(ws_cf.cell(15, c).value) for c in fcols]],
    ["Standard Free Cash Flow (CFO − PP&E)", *[fmt_m(ws_cf.cell(20, c).value) for c in fcols]],
    ["Intangible CapEx / Milestones", *[fmt_m(ws_cf.cell(16, c).value) for c in fcols]],
    ["GSK Reported Free Cash Flow (Memo)", *[fmt_m(ws_cf.cell(22, c).value) for c in fcols]],
    ["Business Acquisitions (Net of Cash)", *[fmt_m(ws_cf.cell(17, c).value) for c in fcols]],
    ["Dividends Paid to GSK Shareholders", *[fmt_m(ws_cf.cell(25, c).value) for c in fcols]],
    ["Share Repurchases (Treasury Shares)", *[fmt_m(ws_cf.cell(26, c).value) for c in fcols]],
    ["Ending Cash & Cash Equivalents", *[fmt_m(ws_cf.cell(32, c).value) for c in fcols]],
    ["Total Gross Borrowings (ST + LT)", *[fmt_m(ws_bs.cell(37, c).value) for c in fcols]],
    ["Reported Net Debt (£m)", *[fmt_m(ws_bs.cell(53, c).value) for c in fcols]],
    ["Contingent Consideration Liabilities (CCLs)", *[fmt_m(ws_bs.cell(38, c).value) for c in fcols]],
    ["Reported Net Debt / Core EBITDA (x)", *[fmt_x(ws_bs.cell(54, c).value, 2) for c in fcols]],
    ["Economic Net Debt (incl. CCL & ViiV) / EBITDA", *[fmt_x(ws_bs.cell(55, c).value, 2) for c in fcols]],
]
add_styled_table(doc, ["Cash Flow & Leverage Summary (£m, Base Case)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
                 cf_tbl_rows, col_widths=[2.65, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
                 right_align_from=1, highlight_rows={0, 2, 10, 12}, font_size=7.3,
                 source_note="GSK Form 20-F, Q3 2026 Form 6-K & Internal Cash Flow / Balance Sheet Tabs [ASSUMPTION].")

for fn, cap in [
    ("chart_14_cash_flow_and_fcf_conversion.png", "Operating Cash Flow, Standard FCF, GSK Reported FCF & Total Reinvestment (FY2022A–FY2030E)"),
    ("chart_15_net_debt_and_deleveraging.png", "Post-Nuvalent Balance Sheet Deleveraging: Reported Net Debt & Economic Leverage Multiples (FY2022A–FY2030E)"),
    ("chart_16_capital_allocation_shareholder_returns.png", "Capital Allocation Priorities: Progressive Dividends (70p→82p), Share Buybacks & Bolt-On M&A"),
]:
    fig_counter[0] += 1
    add_chart(doc, fn, fig_counter[0], cap)

# 4.4 Bear / Base / Bull Scenario Framework
add_h2(doc, "4.4 Bear / Base / Bull Scenario Trajectories")
add_body_p(
    doc,
    "Our workbook incorporates a dynamic three-case CHOOSE architecture (Bear = 1, Base = 2, Bull = 3) stress-tested with zero balance-sheet or cash-flow breaks across all scenarios (an automated minimum-cash revolver sweep maintains liquidity >= £2,500M in the Bear Case). Key divergence drivers center on 2028–2030 oral Dolutegravir erosion speed (-35%/-45%/-35% Bear vs. -26%/-36%/-28% Base vs. -22%/-30%/-24% Bull), specialty launch uptake (Jideytro, Nelkarmi, Hibsago, Exdensur, Blenrep), and terminal growth / exit multiple assumptions."
)
fig_counter[0] += 1
add_chart(doc, "chart_18_scenario_revenue_and_eps.png", fig_counter[0],
          "Bear / Base / Bull Scenario Revenue & Core Diluted EPS Trajectories (FY2025A–FY2030E)")

# ===========================================================================
# SECTION 5: VALUATION ANALYSIS (Task 3 + Live Tables + Charts)
# ===========================================================================
add_h1(doc, "5. VALUATION ANALYSIS — WACC, DCF, COMPS & FOOTBALL FIELD", page_break=True)

val_md = VALUATION_PATH.read_text(encoding="utf-8")
m_cat = re.search(r'^## 6\. KEY CATALYSTS', val_md, flags=re.M)
val_body = val_md[:m_cat.start()]
val_catalysts = val_md[m_cat.start():]

render_markdown_block(
    doc, val_body, heading_offset=2, skip_h1=True,
    chart_hooks={
        "ENTERPRISE-TO-EQUITY BRIDGE": [
            ("chart_17_viiv_nci_and_ccl_ev_bridge.png", "Complete Economic EV-to-Equity Bridge Showing £23.7B Gross Debt, £2.7B ViiV NCI & £6.6B CCLs"),
        ],
        "Terminal Value, Diagnostic Disclosure": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Live 5×5 DCF Sensitivity Heatmap — Implied Share Price (£) Across GBP WACC and Terminal Growth Rate (g)"),
        ],
        "COMPARABLE COMPANY ANALYSIS": [
            ("chart_19_peer_ev_ebitda_comparison.png", "Global Large-Cap Biopharma Trading Comps: EV / LTM EBITDA Comparison vs. 14.4x Peer Median"),
            ("chart_20_peer_forward_pe_vs_growth.png", "Peer Valuation vs. Profitability Matrix: GSK Priced Below Peer Trend Despite 35% Core EBITDA Margin"),
        ],
        "SCENARIO ANALYSIS & PROBABILITY-WEIGHTED": [
            ("chart_32_valuation_football_field.png", "Multi-Methodology Valuation Football Field Supporting £24.00 (2,400p) 12-Month Target Price & BUY Rating"),
        ],
    },
    fig_counter=fig_counter
)

# Add second 5x5 Sensitivity Grid (WACC x Exit EV/EBITDA Multiple) from DCF tab R73:G78
add_h3(doc, "Cross-Check 5×5 DCF Sensitivity Matrix — WACC vs. Terminal Exit EV/EBITDA Multiple (£ / share)")
m_hdrs = ["WACC \\ Exit Mult."] + [f"{float(ws_dcf.cell(73, c).value):.2f}x" for c in range(3, 8)]
m_rows = []
for r in range(74, 79):
    w_lbl = f"{float(ws_dcf.cell(r, 2).value)*100:.2f}%"
    vals = [f"£{float(ws_dcf.cell(r, c).value):.2f}" for c in range(3, 8)]
    m_rows.append([w_lbl] + vals)
add_styled_table(doc, m_hdrs, m_rows, col_widths=[1.45, 1.12, 1.12, 1.12, 1.12, 1.12],
                 right_align_from=1, highlight_rows={2}, font_size=8.0,
                 source_note="Internal Financial Model (DCF tab live-formula grid R73:G78, Base Center 8.49% / 10.0x = £23.86) [ASSUMPTION].")

# ===========================================================================
# SECTION 6: CATALYSTS, KILL SWITCHES & THESIS MONITORING CHECKLIST
# ===========================================================================
add_h1(doc, "6. CATALYSTS, KILL SWITCHES & THESIS MONITORING CHECKLIST", page_break=True)
render_markdown_block(doc, val_catalysts, heading_offset=2, skip_h1=True, fig_counter=fig_counter)

# Append Section 4 of thesis.md (Monitoring Checklist & Kill Switches)
m_mon = re.search(r'^## 4\. THESIS MONITORING CHECKLIST', thesis_md, flags=re.M)
if m_mon:
    render_markdown_block(doc, thesis_md[m_mon.start():], heading_offset=2, skip_h1=True, fig_counter=fig_counter)

# ===========================================================================
# APPENDIX A: EXTENDED 9-YEAR MODEL SCHEDULES (FY2022A–FY2030E)
# ===========================================================================
add_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES (FY2022A–FY2030E)", page_break=True)

all_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
all_hdrs = ["Line Item (£m, Base Case)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
cw_10 = [2.10] + [0.55] * 9

add_h2(doc, "A.1 Consolidated Balance Sheet Summary (FY2022A–FY2030E)")
bs_rows = [
    ["Cash & Liquid Investments", *[fmt_m((ws_bs.cell(16, c).value or 0) + (ws_bs.cell(17, c).value or 0)) for c in all_cols]],
    ["Trade Receivables & Inventories", *[fmt_m((ws_bs.cell(18, c).value or 0) + (ws_bs.cell(19, c).value or 0)) for c in all_cols]],
    ["Total Current Assets", *[fmt_m(ws_bs.cell(21, c).value) for c in all_cols]],
    ["PP&E & Right-of-Use Assets", *[fmt_m((ws_bs.cell(6, c).value or 0) + (ws_bs.cell(7, c).value or 0)) for c in all_cols]],
    ["Goodwill & Other Intangibles", *[fmt_m((ws_bs.cell(8, c).value or 0) + (ws_bs.cell(9, c).value or 0)) for c in all_cols]],
    ["Total Non-Current Assets", *[fmt_m(ws_bs.cell(13, c).value) for c in all_cols]],
    ["TOTAL ASSETS", *[fmt_m(ws_bs.cell(23, c).value) for c in all_cols]],
    ["Short-Term Borrowings", *[fmt_m(ws_bs.cell(26, c).value) for c in all_cols]],
    ["Long-Term Borrowings", *[fmt_m(ws_bs.cell(31, c).value) for c in all_cols]],
    ["Contingent Consideration (Cur+NC)", *[fmt_m(ws_bs.cell(38, c).value) for c in all_cols]],
    ["Trade Payables & Other Liab.", *[fmt_m(ws_bs.cell(36, c).value - ws_bs.cell(37, c).value - ws_bs.cell(38, c).value) for c in all_cols]],
    ["TOTAL LIABILITIES", *[fmt_m(ws_bs.cell(36, c).value) for c in all_cols]],
    ["Total Shareholders' Equity", *[fmt_m(ws_bs.cell(43, c).value) for c in all_cols]],
    ["Non-Controlling Interests (Book)", *[fmt_m(ws_bs.cell(44, c).value) for c in all_cols]],
    ["TOTAL EQUITY", *[fmt_m(ws_bs.cell(45, c).value) for c in all_cols]],
    ["Balance Sheet Check (A - L&E)", *[fmt_m(ws_bs.cell(47, c).value) for c in all_cols]],
]
add_styled_table(doc, all_hdrs, bs_rows, col_widths=cw_10, right_align_from=1,
                 highlight_rows={6, 11, 14, 15}, font_size=6.8,
                 source_note="GSK Form 20-F (FY2022–FY2025) & Internal Model (Balance Sheet tab) [ASSUMPTION].")

add_h2(doc, "A.2 Complete 10-Peer Global Biopharma Comparable Companies Schedule")
comp_hdrs = ["Company (Ticker)", "Mkt Cap ($B)", "EV ($B)", "LTM Rev ($B)", "YoY %", "EBITDA Mgn", "EV/Rev", "EV/EBITDA"]
comp_rows = []
for r in range(6, 16):
    comp_rows.append([
        str(ws_comp.cell(r, 1).value),
        f"${float(ws_comp.cell(r, 4).value)/1000:.1f}B",
        f"${float(ws_comp.cell(r, 6).value)/1000:.1f}B",
        f"${float(ws_comp.cell(r, 7).value)/1000:.1f}B",
        fmt_pct(ws_comp.cell(r, 8).value),
        fmt_pct(ws_comp.cell(r, 11).value),
        fmt_x(ws_comp.cell(r, 12).value),
        fmt_x(ws_comp.cell(r, 13).value),
    ])
for r in [17, 18, 19, 20, 21]:
    comp_rows.append([
        str(ws_comp.cell(r, 1).value), "—", "—", "—",
        fmt_pct(ws_comp.cell(r, 8).value),
        fmt_pct(ws_comp.cell(r, 11).value),
        fmt_x(ws_comp.cell(r, 12).value),
        fmt_x(ws_comp.cell(r, 13).value),
    ])
comp_rows.append([
    "GSK plc (LSE: GSK.L — USD Equiv.)",
    f"${float(ws_comp.cell(23, 4).value)/1000:.1f}B",
    f"${float(ws_comp.cell(23, 6).value)/1000:.1f}B",
    f"${float(ws_comp.cell(23, 7).value)/1000:.1f}B",
    fmt_pct(ws_comp.cell(23, 8).value),
    fmt_pct(ws_comp.cell(23, 11).value),
    fmt_x(ws_comp.cell(23, 12).value),
    fmt_x(ws_comp.cell(23, 13).value),
])
add_styled_table(doc, comp_hdrs, comp_rows, col_widths=[2.15, 0.72, 0.72, 0.76, 0.62, 0.72, 0.65, 0.71],
                 right_align_from=1, highlight_rows={12, 15}, font_size=7.2,
                 source_note="Yahoo Finance (2026-11-27 close), SEC Filings & Internal Model (Comparable Companies tab; GBP/USD = 1.3107).")

# ===========================================================================
# APPENDIX B: DATA SOURCES & PRIMARY REFERENCES (Task 1 Section 10)
# ===========================================================================
add_h1(doc, "APPENDIX B: DATA SOURCES & PRIMARY REGULATORY REFERENCES", page_break=True)
render_markdown_block(doc, part_refs, heading_offset=2, skip_h1=True, fig_counter=fig_counter)

# ===========================================================================
# APPENDIX C: IMPORTANT DISCLOSURES & DISCLAIMERS (MANDATORY)
# ===========================================================================
add_h1(doc, "APPENDIX C: IMPORTANT DISCLOSURES & DISCLAIMERS", page_break=True)

disclosures = [
    ("Draft Status & Internal Review Only",
     "This report is an internal research DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) prepared for review by [ANALYST NAME — REVIEW REQUIRED]. It has not been approved for external publication, distribution, or client dissemination, and must not be construed as an offer, solicitation, or personalized recommendation to buy, sell, or hold any security."),
    ("Standardized Investment Rating System",
     "Ratings reflect expected 12-month price appreciation relative to the market close anchor date (2026-11-27): BUY (>= +15.0% implied price upside), HOLD (-10.0% to +15.0%), and SELL (<= -10.0%). GSK plc is rated BUY based on +23.6% implied 12-month price appreciation (£24.00 target vs. £19.425 close; +27.2% total return including 3.6% guided FY2026E dividend yield)."),
    ("Currency, Dual-Listing & Accounting Basis Disclosures",
     "GSK plc reports audited consolidated financial statements under IFRS in British Pounds Sterling (£m). Primary equity shares trade on the London Stock Exchange (LSE: GSK.L) in British Pence (GBp, where 100p = £1.00), and American Depositary Shares trade on the New York Stock Exchange (NYSE: GSK) at a 2:1 ordinary-to-ADS ratio ($50.95 close on 2026-11-27 vs. $50.92 spot FX parity at GBP/USD 1.3107). GAAP/IFRS metrics and Non-IFRS Core metrics (excluding acquisition amortisation, intangible impairments, major restructuring, and contingent consideration remeasurements) are presented separately throughout; Stock-Based Compensation is strictly expensed in IFRS EBIT and DCF Unlevered Free Cash Flow."),
    ("Data Integrity, Forward-Looking Statements & Key Risks",
     "All historical financial figures are sourced from GSK plc's audited SEC EDGAR Form 20-F filings (CIK 0001131399) and official Q1–Q3 2026 Form 6-K / RNS IFRS quarterly releases. Forward projections (FY2026E–FY2030E), scenario trajectories, and valuation parameters are explicit analyst estimates labeled [ASSUMPTION] and carry material forecasting uncertainty. Equity investing in global biopharmaceuticals involves substantial risks, including clinical trial failures, regulatory rejections, patent expirations (notably 2028–2030 dolutegravir LOE), government drug pricing intervention (US IRA / MFN), tariff policy changes, vaccine policy volatility, currency fluctuations, and M&A integration risk. Past performance is not indicative of future results."),
]
for d_title, d_body in disclosures:
    add_h3(doc, d_title)
    add_body_p(doc, d_body, space_after=5, font_size=8.8, color=RGB_MUTED)

# Save DOCX
doc.save(OUT_DOCX)
print(f"Successfully assembled institutional DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) with {fig_counter[0]} embedded charts.")
