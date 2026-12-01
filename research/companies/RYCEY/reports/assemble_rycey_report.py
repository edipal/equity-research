#!/usr/bin/env python3
"""
Rolls-Royce Holdings plc (OTCMKTS: RYCEY | LSE: RR.L)
Task 5: Institutional Initiating Coverage DOCX Assembly Script
Reads live cached values from RYCEY_Financial_Model_2026-11-30.xlsx,
markdown content from Research Document, Valuation Analysis, Thesis, and Source Log,
and embeds all 22 300-DPI PNG charts cleanly into RYCEY_Initiation_Report_2026-11-30.docx.
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO = Path("/home/antigravity/edipal/equity-research")
BASE = REPO / "research/companies/RYCEY"
MODEL_PATH = BASE / "models/RYCEY_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE / "reports/RYCEY_Research_Document_2026-11-30.md"
VALUATION_MD = BASE / "reports/RYCEY_Valuation_Analysis_2026-11-30.md"
THESIS_MD = BASE / "thesis.md"
SOURCE_LOG_MD = BASE / "data/source_log.md"
CHARTS_DIR = BASE / "reports/charts"
OUT_DOCX = BASE / "reports/RYCEY_Initiation_Report_2026-11-30.docx"

# Institutional Color Palette
NAVY_HEX = "1F4E79"
BLUE_HEX = "2E75B6"
LIGHT_BG = "EAF1F8"
STRIPE_BG = "F5F8FC"
AMBER_BG = "FFF3CD"
AMBER_BORDER = "D39E00"
AMBER_TEXT = RGBColor(0x7A, 0x4F, 0x01)
HOLD_BG = "E8F0F8"
BORDER_HEX = "D0D7DE"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
BLUE_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x1F, 0x23, 0x28)
MUTED_RGB = RGBColor(0x57, 0x60, 0x6A)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x38)
RED_RGB = RGBColor(0xB0, 0x1E, 0x1E)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"


# ---------------------------------------------------------------------------
# Low-level XML Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag == qn("w:shd"):
            tcPr.remove(child)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX, sz="4", inner_v=False, outer=True) -> None:
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag == qn("w:tblBorders"):
            tblPr.remove(child)
    v_val = "single" if inner_v else "none"
    o_val = "single" if outer else "none"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'  <w:left w:val="{o_val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="{o_val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="{v_val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_borderless_table(table) -> None:
    tblPr = table._tbl.tblPr
    for child in list(tblPr):
        if child.tag == qn("w:tblBorders"):
            tblPr.remove(child)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/><w:bottom w:val="none"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_bottom_border(paragraph, color=NAVY_HEX, sz="12") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="3" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def add_field(paragraph, field_code: str, font_size=8.5, color=MUTED_RGB) -> None:
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.color.rgb = color
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_code} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def add_hyperlink(paragraph, text: str, url: str, font_size=8.5, color_hex="1F4E79") -> None:
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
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
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def enable_update_fields_on_open(doc: Document) -> None:
    settings = doc.settings.element
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings.append(upd)


# ---------------------------------------------------------------------------
# Inline Markdown Parser (Zero Raw Tokens Guaranteed)
# ---------------------------------------------------------------------------
INLINE_RE = re.compile(
    r"(\[([^\]]+)\]\((https?://[^)]+)\)"  # [text](url)
    r"|\*\*([^*]+)\*\*"                   # **bold**
    r"|`([^`]+)`"                         # `code`
    r"|\*([^*]+)\*)"                      # *italic*
)


def strip_md_plain(text: str) -> str:
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    text = text.replace("**", "").replace("`", "")
    text = re.sub(r"(?<!\w)\*([^*]+)\*(?!\w)", r"\1", text)
    return text.strip()


def add_formatted_runs(p, text: str, font_size=9.5, base_color=DARK_RGB, base_bold=False, base_italic=False) -> None:
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = base_italic
        if m.group(2) and m.group(3):
            add_hyperlink(p, m.group(2), m.group(3), font_size=font_size)
        elif m.group(4) is not None:
            r = p.add_run(m.group(4))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = True
            r.italic = base_italic
        elif m.group(5) is not None:
            r = p.add_run(m.group(5))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = NAVY_RGB
            r.bold = base_bold
        elif m.group(6) is not None:
            r = p.add_run(m.group(6))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
            r.bold = base_bold
            r.italic = True
        pos = m.end()
    if pos < len(text):
        rem = text[pos:].replace("**", "").replace("`", "")
        r = p.add_run(rem)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        r.bold = base_bold
        r.italic = base_italic


# ---------------------------------------------------------------------------
# Styled Document Primitives
# ---------------------------------------------------------------------------
def add_section_h1(doc: Document, title: str, page_break=False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(level=1)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    add_bottom_border(p, color=NAVY_HEX, sz="10")


def add_section_h2(doc: Document, title: str) -> None:
    p = doc.add_heading(level=2)
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = BLUE_RGB


def add_section_h3(doc: Document, title: str) -> None:
    p = doc.add_heading(level=3)
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body_p(doc: Document, text: str, space_after=4.5, font_size=9.5, italic=False, color=DARK_RGB) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.13
    add_formatted_runs(p, text, font_size=font_size, base_color=color, base_italic=italic)


def add_bullet_p(doc: Document, text: str, bullet="■ ", font_size=9.3, space_after=3.2, indent=0.18) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(indent)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(font_size - 0.5)
    rb.font.color.rgb = NAVY_RGB
    rb.bold = True
    add_formatted_runs(p, text, font_size=font_size, base_color=DARK_RGB)


def add_callout_box(doc: Document, title: str, body: str, fill_hex=LIGHT_BG, border_hex=NAVY_HEX) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    cell = tbl.cell(0, 0)
    cell.width = Inches(7.2)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)
    set_row_cant_split(tbl.rows[0])
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + ": ")
    rt.font.name = "Calibri"
    rt.font.size = Pt(9.5)
    rt.bold = True
    rt.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, body, font_size=9.2, base_color=DARK_RGB)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_cols: set[int] | None = None,
    bold_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source_note: str | None = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.bold = True
        rc.font.color.rgb = NAVY_RGB

    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color=BORDER_HEX, sz="4", inner_v=False, outer=False)

    if col_widths is None:
        total_w = 7.2
        first_w = min(2.3, total_w * 0.30) if ncols > 4 else total_w / ncols
        rem_w = (total_w - first_w) / max(1, ncols - 1) if ncols > 4 else total_w / ncols
        col_widths = [first_w] + [rem_w] * (ncols - 1) if ncols > 4 else [total_w / ncols] * ncols

    if right_align_cols is None:
        right_align_cols = set()

    # Header row
    hdr_row = tbl.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Inches(col_widths[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(strip_md_plain(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_bold = (bold_rows is not None and i in bold_rows) or any(
            str(rdata[0]).strip().startswith(k) for k in ("**", "Total", "TOTAL", "Blended", "Base Case", "Median", "Mean", "Underlying Revenue", "Underlying Operating Profit", "Underlying EBITDA", "Underlying Net Income", "Management Free Cash Flow", "Net Cash Flow", "Enterprise Value", "Implied Equity Value", "Implied Share Price", "12-Month", "WACC")
        )
        bg = LIGHT_BG if is_bold else (STRIPE_BG if i % 2 == 1 else "FFFFFF")
        for j in range(ncols):
            val = str(rdata[j]) if j < len(rdata) else ""
            cell = row.cells[j]
            cell.width = Inches(col_widths[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            add_formatted_runs(p, val, font_size=font_size, base_color=DARK_RGB, base_bold=is_bold)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source_note}")
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.italic = True
        rs.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, filename: str, fig_caption: str, source: str, width_in: float = 5.85) -> None:
    path = CHARTS_DIR / filename
    assert path.exists(), f"Missing chart file: {path}"
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(6)
    pc.paragraph_format.space_after = Pt(2)
    pc.paragraph_format.keep_with_next = True
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rc = pc.add_run(fig_caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.8)
    rc.bold = True
    rc.font.color.rgb = NAVY_RGB

    pi = doc.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.paragraph_format.space_before = Pt(0)
    pi.paragraph_format.space_after = Pt(1.5)
    pi.paragraph_format.keep_with_next = True
    pi.add_run().add_picture(str(path), width=Inches(width_in))

    ps = doc.add_paragraph()
    ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ps.paragraph_format.space_before = Pt(0)
    ps.paragraph_format.space_after = Pt(6)
    rs = ps.add_run(f"Source: {source}")
    rs.font.name = "Calibri"
    rs.font.size = Pt(7.5)
    rs.italic = True
    rs.font.color.rgb = MUTED_RGB


# ---------------------------------------------------------------------------
# Markdown Section Extractor & Renderer
# ---------------------------------------------------------------------------
def extract_md_sections(md_text: str) -> dict[str, str]:
    """Splits a markdown file by level-2 headings (## ...) into ordered dict."""
    sections: dict[str, str] = {}
    current_key = "_preamble"
    buf: list[str] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            sections[current_key] = "\n".join(buf).strip()
            current_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[current_key] = "\n".join(buf).strip()
    return sections


def render_markdown_body(doc: Document, md_body: str, table_font_size: float = 7.8) -> None:
    """Converts markdown prose, subheadings, bullet lists, and tables to native Word objects."""
    lines = md_body.splitlines()
    i = 0
    n = len(lines)
    while i < n:
        raw = lines[i].rstrip()
        s = raw.strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("#### "):
            add_section_h3(doc, strip_md_plain(s[5:]))
            i += 1
            continue
        if s.startswith("### "):
            add_section_h2(doc, strip_md_plain(s[4:]))
            i += 1
            continue
        if s.startswith("## "):
            add_section_h2(doc, strip_md_plain(s[3:]))
            i += 1
            continue
        # Markdown table block
        if s.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdr_cells = [c.strip() for c in s.strip("|").split("|")]
            align_cells = [c.strip() for c in lines[i + 1].strip().strip("|").split("|")]
            right_cols = {idx for idx, a in enumerate(align_cells) if a.endswith(":")}
            t_rows = []
            i += 2
            while i < n and lines[i].strip().startswith("|"):
                row_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(row_cells) < len(hdr_cells):
                    row_cells.append("")
                t_rows.append(row_cells[:len(hdr_cells)])
                i += 1
            # Infer numeric right-alignment if markdown didn't mark :---
            if not right_cols and t_rows:
                for col_idx in range(1, len(hdr_cells)):
                    sample = strip_md_plain(t_rows[0][col_idx])
                    if re.match(r"^[£$+\-(]?\d", sample):
                        right_cols.add(col_idx)
            add_styled_table(doc, hdr_cells, t_rows, right_align_cols=right_cols, font_size=table_font_size)
            continue
        # Bullet or numbered list item
        if re.match(r"^[-*]\s+", s):
            add_bullet_p(doc, s[2:].strip(), bullet="■ ")
            i += 1
            continue
        m_num = re.match(r"^(\d+\.)\s+(.*)$", s)
        if m_num:
            add_bullet_p(doc, m_num.group(2).strip(), bullet=f"{m_num.group(1)} ", indent=0.24)
            i += 1
            continue
        # Blockquote
        if s.startswith(">"):
            add_callout_box(doc, "Analytical Note", s.lstrip("> ").strip())
            i += 1
            continue
        # Regular paragraph (merge consecutive non-special lines)
        para_lines = [s]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt == "---" or nxt.startswith("#") or nxt.startswith("|") or re.match(r"^[-*]\s+", nxt) or re.match(r"^\d+\.\s+", nxt) or nxt.startswith(">"):
                break
            para_lines.append(nxt)
            i += 1
        add_body_p(doc, " ".join(para_lines))


# ---------------------------------------------------------------------------
# Formatting Helpers for Model Numbers
# ---------------------------------------------------------------------------
def fmt_num(v, dec=0, prefix="", suffix="") -> str:
    if v is None or v == "":
        return "—"
    try:
        x = float(v)
    except (TypeError, ValueError):
        return str(v)
    if x < 0:
        return f"({prefix}{abs(x):,.{dec}f}{suffix})"
    return f"{prefix}{x:,.{dec}f}{suffix}"


def fmt_pct(v, dec=1) -> str:
    if v is None or v == "":
        return "—"
    try:
        x = float(v) * 100.0
    except (TypeError, ValueError):
        return str(v)
    return f"{x:.{dec}f}%"


def fmt_mult(v, dec=1) -> str:
    if v is None or v == "":
        return "—"
    try:
        x = float(v)
    except (TypeError, ValueError):
        return str(v)
    return f"{x:.{dec}f}x"


# ---------------------------------------------------------------------------
# Main Document Builder
# ---------------------------------------------------------------------------
def build_report() -> None:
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

    # Extract headline valuation metrics directly from Excel
    curr_gbp = float(ws_val["C6"].value)         # 13.10
    curr_usd = float(ws_val["I6"].value)         # 17.19
    fx_rate = float(ws_val["C8"].value)          # 1.310736
    tgt_gbp = float(ws_val["C22"].value)         # 13.25
    tgt_usd = float(ws_val["E22"].value)         # 17.37
    tgt_gbp_raw = float(ws_val["C21"].value)     # 13.32
    tgt_usd_raw = float(ws_val["E21"].value)     # 17.46
    imp_ret = float(ws_val["C24"].value)         # 0.01145...
    tot_ret = float(ws_val["C25"].value)         # 0.02392...
    div_yield = tot_ret - imp_ret                # 0.01247...
    rating = str(ws_val["C26"].value).strip()    # HOLD
    dil_sh = float(ws_dcf["C12"].value)          # 8187.7
    mkt_cap_gbp = float(ws_dcf["C13"].value)     # 107258.87
    mkt_cap_usd = float(ws_val["I7"].value)      # 140588.06
    ev_gbp = float(ws_val["F8"].value)           # 105114.87
    ev_usd = float(ws_val["I8"].value)           # 137777.84
    wacc = float(ws_wacc["C29"].value)           # 0.09577
    tgr = float(ws_dcf["C41"].value)             # 0.0300
    exit_mult = float(ws_dcf["C42"].value)       # 18.0
    bear_gbp = float(ws_val["F30"].value)        # 9.71
    bear_usd = float(ws_val["H30"].value)        # 12.73
    base_gbp = float(ws_val["F31"].value)        # 13.32
    base_usd = float(ws_val["H31"].value)        # 17.46
    bull_gbp = float(ws_val["F32"].value)        # 16.54
    bull_usd = float(ws_val["H32"].value)        # 21.68
    pw_gbp = float(ws_val["F33"].value)          # 13.22
    pw_usd = float(ws_val["H33"].value)          # 17.33

    # Read markdown documents
    res_secs = extract_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))
    val_secs = extract_md_sections(VALUATION_MD.read_text(encoding="utf-8"))
    th_secs = extract_md_sections(THESIS_MD.read_text(encoding="utf-8"))

    doc = Document()
    enable_update_fields_on_open(doc)

    # Configure base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Page Setup (US Letter, tight institutional margins)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.different_first_page_header_footer = True

    # Running Header (Pages 2+)
    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("INITIATING COVERAGE  |  Rolls-Royce Holdings plc (OTCMKTS: RYCEY | LSE: RR.L)  |  2026-11-30  |  DRAFT")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.8)
    hr.font.color.rgb = MUTED_RGB
    add_bottom_border(hp, color=BORDER_HEX, sz="4")

    # Running Footer (Pages 2+) & First Page Footer
    for ftr in (sec.footer, sec.first_page_footer):
        fp = ftr.paragraphs[0]
        fp.paragraph_format.space_before = Pt(2)
        ftbl = ftr.add_table(rows=1, cols=2, width=Inches(7.2))
        set_borderless_table(ftbl)
        c0, c1 = ftbl.cell(0, 0), ftbl.cell(0, 1)
        c0.width = Inches(5.7)
        c1.width = Inches(1.5)
        p0 = c0.paragraphs[0]
        r0 = p0.add_run(f"{DRAFT_BANNER}  |  Rolls-Royce Holdings plc (RYCEY / RR.L)")
        r0.font.name = "Calibri"
        r0.font.size = Pt(7.5)
        r0.font.color.rgb = MUTED_RGB
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rp = p1.add_run("Page ")
        rp.font.name = "Calibri"; rp.font.size = Pt(7.5); rp.font.color.rgb = MUTED_RGB
        add_field(p1, "PAGE", font_size=7.5, color=MUTED_RGB)
        ro = p1.add_run(" of ")
        ro.font.name = "Calibri"; ro.font.size = Pt(7.5); ro.font.color.rgb = MUTED_RGB
        add_field(p1, "NUMPAGES", font_size=7.5, color=MUTED_RGB)
        fp.paragraph_format.space_after = Pt(0)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (Single Page, Zero Overflow)
    # =========================================================================
    # Top Draft Warning Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    btbl.autofit = False
    bcell = btbl.cell(0, 0)
    bcell.width = Inches(7.2)
    set_cell_shading(bcell, AMBER_BG)
    set_cell_margins(bcell, top=35, bottom=35, left=80, right=80)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run(DRAFT_BANNER)
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.bold = True; br.font.color.rgb = AMBER_TEXT

    # Masthead Header Table
    mtbl = doc.add_table(rows=1, cols=2)
    mtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    mtbl.autofit = False
    set_borderless_table(mtbl)
    mc0, mc1 = mtbl.cell(0, 0), mtbl.cell(0, 1)
    mc0.width = Inches(4.75); mc1.width = Inches(2.45)
    set_cell_margins(mc0, top=45, bottom=35, left=0, right=60)
    set_cell_margins(mc1, top=45, bottom=35, left=60, right=0)

    mp0 = mc0.paragraphs[0]
    mp0.paragraph_format.space_after = Pt(0)
    r_tag = mp0.add_run("INITIATING COVERAGE   |   EQUITY RESEARCH (DRAFT)\n")
    r_tag.font.name = "Calibri"; r_tag.font.size = Pt(8.0); r_tag.bold = True; r_tag.font.color.rgb = BLUE_RGB
    r_co = mp0.add_run("Rolls-Royce Holdings plc\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(16.5); r_co.bold = True; r_co.font.color.rgb = NAVY_RGB
    r_sub = mp0.add_run("OTCMKTS: RYCEY (1:1 USD ADR)  |  LSE: RR.L (FTSE 100)  |  UK-Adopted IFRS (GBP)")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(7.9); r_sub.font.color.rgb = MUTED_RGB

    mp1 = mc1.paragraphs[0]
    mp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    mp1.paragraph_format.space_after = Pt(0)
    r_dt = mp1.add_run("Report Date: 2026-11-30\nMarket Close: 2026-11-27\n")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.0); r_dt.bold = True; r_dt.font.color.rgb = DARK_RGB
    r_an = mp1.add_run("[ANALYST NAME — REVIEW REQUIRED]\nAerospace, Defense & Power")
    r_an.font.name = "Calibri"; r_an.font.size = Pt(7.6); r_an.font.color.rgb = MUTED_RGB

    # Accent Divider Rule
    p_rule = doc.add_paragraph()
    p_rule.paragraph_format.space_before = Pt(0); p_rule.paragraph_format.space_after = Pt(2)
    add_bottom_border(p_rule, color=NAVY_HEX, sz="12")

    # Headline Title
    p_hl = doc.add_paragraph()
    p_hl.paragraph_format.space_before = Pt(0); p_hl.paragraph_format.space_after = Pt(3)
    r_hl = p_hl.add_run(
        "Generational Turnaround Priced In: Widebody Monopoly & AI Data-Center Power Surge "
        "Balanced by 5.18% UK Gilts and Valuation Discipline — Initiating at HOLD"
    )
    r_hl.font.name = "Calibri"; r_hl.font.size = Pt(10.2); r_hl.bold = True; r_hl.font.color.rgb = NAVY_RGB

    # Two-Column Tear Sheet Body (Left: Figure 1 + 4 Thesis Bullets | Right: Rating & Market Box)
    body_tbl = doc.add_table(rows=1, cols=2)
    body_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    body_tbl.autofit = False
    set_borderless_table(body_tbl)
    # Enforce strict fixed column widths in LibreOffice/Word via tblLayout + tblGrid + tcW
    bt_pr = body_tbl._tbl.tblPr
    bt_pr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    bt_grid = body_tbl._tbl.tblGrid
    for gc in list(bt_grid):
        bt_grid.remove(gc)
    for w_in in (4.55, 2.65):
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(w_in * 1440)))
        bt_grid.append(gc)

    lc, rc = body_tbl.cell(0, 0), body_tbl.cell(0, 1)
    for cell, w_in in ((lc, 4.55), (rc, 2.65)):
        cell.width = Inches(w_in)
        tcPr = cell._tc.get_or_add_tcPr()
        for child in list(tcPr):
            if child.tag == qn("w:tcW"):
                tcPr.remove(child)
        tcW = OxmlElement("w:tcW")
        tcW.set(qn("w:w"), str(int(w_in * 1440)))
        tcW.set(qn("w:type"), "dxa")
        tcPr.append(tcW)
    set_cell_margins(lc, top=0, bottom=0, left=0, right=65)
    set_cell_margins(rc, top=0, bottom=0, left=45, right=0)

    # Left Column: Figure 1 (unclipped inside fixed 4.55" column) + 4 Quantified Square Bullets
    p_fig1 = lc.paragraphs[0]
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(0); p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.10))

    p_f1c = lc.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_before = Pt(0); p_f1c.paragraph_format.space_after = Pt(2.5)
    rf1c = p_f1c.add_run("Figure 1: 24-Month RYCEY Performance vs. FTSE 100 & S&P 500 (yfinance, 2026-11-27)")
    rf1c.font.name = "Calibri"; rf1c.font.size = Pt(6.9); rf1c.italic = True; rf1c.font.color.rgb = MUTED_RGB

    p_th = lc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(0.5); p_th.paragraph_format.space_after = Pt(1.5)
    rth = p_th.add_run("KEY INVESTMENT HIGHLIGHTS")
    rth.font.name = "Calibri"; rth.font.size = Pt(8.0); rth.bold = True; rth.font.color.rgb = NAVY_RGB

    tear_bullets = [
        "**Initiating at HOLD (£13.25 / 1,325p | $17.37 ADR; +1.15% Price / +2.39% Total Return):** At £13.10 ($17.19), RR.L trades at 18.0x FY26E EV/EBITDA (16.1x FY27E) & 28.7x P/E. With 5.18% UK Gilts (WACC 9.58%), risk/reward is symmetric (-25.9% Bear vs. +26.3% Bull).",
        "**Widebody Monopoly & AI Power Surge:** Civil holds 100% exclusivity on A350/A330neo (~2,500 backlog; 10M26 EFH 114% of 2019), while Power Systems 9M26 orders jumped +62% YoY to record £8.6B backlog on AI data centers.",
        "**S&P A- Fortress & £7B–£9B Capital Return:** H1 2026 net cash hit £2.14B (£3.83B financial net cash ex-leases), funding an accelerated £1.5B interim buyback (within £7B–£9B 2026–2028) and 32% dividend payout.",
        "**Cash-Quality Discipline Caps Rating:** We fade Civil LTSA inflows (£940M FY28E to £440M FY30E) and adjust for £497M H1 26 contract catch-ups; the 25 Feb 2027 mid-term target revision is the decisive catalyst.",
    ]
    for tb in tear_bullets:
        pb = lc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.13)
        pb.paragraph_format.first_line_indent = Inches(-0.10)
        pb.paragraph_format.space_before = Pt(0)
        pb.paragraph_format.space_after = Pt(1.8)
        pb.paragraph_format.line_spacing = 1.03
        rb = pb.add_run("■ ")
        rb.font.name = "Calibri"; rb.font.size = Pt(7.0); rb.font.color.rgb = NAVY_RGB
        add_formatted_runs(pb, tb, font_size=7.4, base_color=DARK_RGB)

    # Right Column: Rating Badge + Compact Market Data Table
    rc.paragraphs[0].paragraph_format.space_before = Pt(0)
    rc.paragraphs[0].paragraph_format.space_after = Pt(0)
    rc.paragraphs[0].paragraph_format.line_spacing = Pt(1)

    rtbl = rc.add_table(rows=16, cols=2)
    rtbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    rtbl.autofit = False
    set_table_borders(rtbl, color=BORDER_HEX, sz="4", inner_v=False, outer=True)

    # Row 0: Merged Rating Header (Primary GBP first alongside USD ADR)
    c_rat = rtbl.cell(0, 0).merge(rtbl.cell(0, 1))
    set_cell_shading(c_rat, NAVY_HEX)
    set_cell_margins(c_rat, top=36, bottom=36, left=45, right=45)
    pr0 = c_rat.paragraphs[0]
    pr0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr0.paragraph_format.space_after = Pt(0)
    rr0 = pr0.add_run(f"RATING: {rating}\n")
    rr0.font.name = "Calibri"; rr0.font.size = Pt(11.0); rr0.bold = True; rr0.font.color.rgb = WHITE_RGB
    rr1 = pr0.add_run(f"12M Target: £{tgt_gbp:.2f} (1,325p)  |  ${tgt_usd:.2f} ADR\nImplied Return: {imp_ret*100:+.2f}%  (Total: {tot_ret*100:+.2f}%)")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(7.5); rr1.font.color.rgb = RGBColor(0xD9, 0xE8, 0xF7)

    kv_rows = [
        ("Current Price (RR.L, GBP)", f"£{curr_gbp:.2f} (1,310.0p)"),
        ("RYCEY Price (USD ADR)", f"${curr_usd:.2f}"),
        ("52-Week Range (GBP)", "£9.90 – £15.86"),
        ("52-Week Range (USD)", "$13.75 – $21.27"),
        ("Spot FX (GBP/USD)", f"{fx_rate:.4f}"),
        ("Diluted Shares", f"{dil_sh:,.1f}M"),
        ("Market Cap (GBP / USD)", f"£{mkt_cap_gbp/1000:.2f}B / ${mkt_cap_usd/1000:.2f}B"),
        ("Enterprise Value", f"£{ev_gbp/1000:.2f}B / ${ev_usd/1000:.2f}B"),
        ("Net Cash (H1 26 IFRS)", "£2,136M (£3,829M fin.)"),
        ("FY27E Div. Yield", f"{div_yield*100:.2f}% (32% payout)"),
        ("S&P Credit Rating", "A- (Stable, Sep 2026)"),
        ("GBP WACC / Term. g", f"{wacc*100:.2f}% / {tgr*100:.2f}%"),
        ("DCF Exit Multiple", f"{exit_mult:.1f}x FY30E EBITDA"),
        ("Bear / Bull (GBP)", f"£{bear_gbp:.2f} / £{bull_gbp:.2f}"),
        ("Bear / Bull (USD)", f"${bear_usd:.2f} / ${bull_usd:.2f}"),
    ]
    for idx, (k, v) in enumerate(kv_rows, start=1):
        row = rtbl.rows[idx]
        set_row_cant_split(row)
        bg = STRIPE_BG if idx % 2 == 0 else "FFFFFF"
        c_k, c_v = row.cells[0], row.cells[1]
        c_k.width = Inches(1.22); c_v.width = Inches(1.33)
        set_cell_shading(c_k, bg); set_cell_shading(c_v, bg)
        set_cell_margins(c_k, top=18, bottom=18, left=38, right=22)
        set_cell_margins(c_v, top=18, bottom=18, left=18, right=38)
        pk = c_k.paragraphs[0]; pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(7.1); rk.font.color.rgb = MUTED_RGB
        pv = c_v.paragraphs[0]; pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(7.1); rv.bold = True; rv.font.color.rgb = DARK_RGB

    # Bottom of Page 1: Ultra-Clean Single-Line Financial & Valuation Summary Table (FY23A–FY27E)
    p_fs = doc.add_paragraph()
    p_fs.paragraph_format.space_before = Pt(3); p_fs.paragraph_format.space_after = Pt(1.5)
    rfs = p_fs.add_run("FINANCIAL & VALUATION SUMMARY (UK-ADOPTED IFRS UNDERLYING BASIS, GBP £M EXCEPT PER-SHARE)")
    rfs.font.name = "Calibri"; rfs.font.size = Pt(7.8); rfs.bold = True; rfs.font.color.rgb = NAVY_RGB

    p1_cols = [4, 5, 6, 8, 9]
    p1_headers = ["Metric (£M, except per-share / x)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]

    def is_vals(r, fmt_fn):
        return [fmt_fn(ws_is.cell(r, c).value) for c in p1_cols]

    def cf_vals(r, fmt_fn):
        return [fmt_fn(ws_cf.cell(r, c).value) for c in p1_cols]

    ev_ebitda_vals = [fmt_mult(ev_gbp / float(ws_is.cell(17, c).value)) for c in p1_cols]
    pe_vals = [fmt_mult(curr_gbp / float(ws_is.cell(32, c).value)) for c in p1_cols]

    p1_rows = [
        ["Underlying Revenue (£M)"] + is_vals(6, lambda x: fmt_num(x, 0)),
        ["  YoY Revenue Growth (%)"] + is_vals(7, lambda x: fmt_pct(x, 1)),
        ["Underlying EBIT (£M)"] + is_vals(14, lambda x: fmt_num(x, 0)),
        ["  Underlying EBIT Margin (%)"] + is_vals(15, lambda x: fmt_pct(x, 1)),
        ["Underlying EBITDA (£M)"] + is_vals(17, lambda x: fmt_num(x, 0)),
        ["Underlying Diluted EPS (GBp)"] + is_vals(33, lambda x: fmt_num(x, 2, suffix="p")),
        ["Management Free Cash Flow (£M)"] + cf_vals(35, lambda x: fmt_num(x, 0)),
        ["EV / Underlying EBITDA (x, at £13.10)"] + ev_ebitda_vals,
        ["Price / Underlying EPS (x, at £13.10)"] + pe_vals,
    ]
    p1t = doc.add_table(rows=1 + len(p1_rows), cols=6)
    p1t.alignment = WD_TABLE_ALIGNMENT.CENTER
    p1t.autofit = False
    set_table_borders(p1t, color=BORDER_HEX, sz="4", inner_v=False, outer=False)
    p1_w = [2.75, 0.89, 0.89, 0.89, 0.89, 0.89]
    set_row_header(p1t.rows[0]); set_row_cant_split(p1t.rows[0])
    for j, h in enumerate(p1_headers):
        c = p1t.rows[0].cells[j]; c.width = Inches(p1_w[j])
        set_cell_shading(c, NAVY_HEX); set_cell_margins(c, top=24, bottom=24, left=42, right=42)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(7.2); r.bold = True; r.font.color.rgb = WHITE_RGB
    for i, rdata in enumerate(p1_rows):
        row = p1t.rows[i + 1]; set_row_cant_split(row)
        is_b = i in {0, 2, 4, 6}
        bg = LIGHT_BG if is_b else (STRIPE_BG if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            c = row.cells[j]; c.width = Inches(p1_w[j])
            set_cell_shading(c, bg); set_cell_margins(c, top=16, bottom=16, left=42, right=42)
            p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(val); r.font.name = "Calibri"; r.font.size = Pt(7.1); r.bold = is_b; r.font.color.rgb = DARK_RGB
    ps1 = doc.add_paragraph()
    ps1.paragraph_format.space_before = Pt(1.5); ps1.paragraph_format.space_after = Pt(0)
    rs1 = ps1.add_run("Source: Rolls-Royce FY2023–FY2025 Annual Reports, H1 2026 Results, Nov 2026 Trading Update, and draft financial model [ASSUMPTION].")
    rs1.font.name = "Calibri"; rs1.font.size = Pt(6.9); rs1.italic = True; rs1.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXHIBITS DIRECTORY
    # =========================================================================
    add_section_h1(doc, "TABLE OF CONTENTS & EXHIBITS DIRECTORY", page_break=True)

    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(4)
    r_tn = p_toc_note.add_run(
        "Word Auto-TOC Field (Right-click -> Update Field in Microsoft Word for dynamic page numbers; "
        "Section & Exhibit Directory below provides immediate navigation for PDF readers):"
    )
    r_tn.font.name = "Calibri"; r_tn.font.size = Pt(8.2); r_tn.italic = True; r_tn.font.color.rgb = MUTED_RGB

    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(6)
    add_field(p_toc, 'TOC \\o "1-2" \\h \\z \\u', font_size=9.0, color=DARK_RGB)

    toc_rows = [
        ["Page 1", "Institutional Tear Sheet", "HOLD rating, $17.37 / 1,325p target, Figure 1 stock chart, 4 thesis highlights, FY23A–FY27E summary"],
        ["Section 1", "Investment Thesis & Catalysts", "5 thesis pillars, valuation discipline, disconfirming kill-switches, and 2027–2028 catalyst calendar"],
        ["Section 2", "Company 101: Overview, Products & Ops", "Civil widebody oligopoly, Defence nuclear/aero, Power Systems AI data centers, SMR, management & governance (Figures 2–8)"],
        ["Section 3", "Industry, Competitive Moats & TAM", "Widebody duopoly dynamics, $280B+ addressable propulsion/power TAM, peer moat matrix"],
        ["Section 4", "Financial Analysis & 3-Statement Model", "FY22A–FY30E P&L, divisional margins, Statutory vs. Underlying IFRS FX hedge bridge, FCF vs. Civil LTSA, balance sheet & buybacks (Figures 9–16)"],
        ["Section 5", "Comprehensive Valuation Analysis", "GBP WACC (9.58%), Perpetuity & Exit Multiple DCF, 5×5 sensitivities, 9-peer Comps, Football Field & Bear/Base/Bull (Figures 17–22)"],
        ["Section 6", "Comprehensive Risk Assessment", "12 structured risks across Company-Specific, Industry/Market, Financial, and Macro/Geopolitical categories"],
        ["Appendix A", "Extended Audited Model Schedules", "Full 9-year FY22A–FY30E Income Statement, Cash Flow & LTSA Bridge, Balance Sheet (Financial Debt vs. IFRS 16), and Divisional Revenue"],
        ["Appendix B", "Primary Data Sources & References", "Hyperlinked primary IR filings, LSE RNS releases, S&P credit update, UK Gilt benchmark, and yfinance feeds"],
        ["Appendix C", "Disclosures & Review Sign-Off", "Draft research guardrails, IFRS vs. Underlying disclosure, [ASSUMPTION] convention, and analyst sign-off block"],
    ]
    add_styled_table(
        doc,
        ["Section", "Title", "Key Contents & Embedded Exhibits"],
        toc_rows,
        col_widths=[0.95, 2.15, 4.10],
        font_size=8.2,
        caption="Report Navigation & Section Overview",
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & CATALYST CALENDAR
    # =========================================================================
    add_section_h1(doc, "1. INVESTMENT THESIS, BULL/BEAR DEBATE & CATALYSTS", page_break=True)
    add_callout_box(
        doc,
        "Initiating Coverage Call — HOLD (£13.25 / 1,325p RR.L | $17.37 RYCEY)",
        f"We initiate coverage on Rolls-Royce Holdings plc with a HOLD rating and a 12-month price target of "
        f"£{tgt_gbp:.2f} (1,325p) per LSE ordinary share (RR.L) / ${tgt_usd:.2f} per 1:1 USD ADR (RYCEY), implying "
        f"{imp_ret*100:+.2f}% price upside ({tot_ret*100:+.2f}% total return including the {div_yield*100:.2f}% FY27E dividend yield) "
        f"from the 2026-11-27 close of £{curr_gbp:.2f} (1,310.0p) / ${curr_usd:.2f}. Operational execution across Civil Aerospace, "
        f"Defence, and Power Systems is exceptional, but at £107.26B ($140.59B) market cap and 18.0x FY26E EV/EBITDA, the equity "
        f"already discounts a major beat above management's February 2026 mid-term targets.",
    )

    for key in (
        "1. Core Investment Thesis (Why HOLD at £13.10 / $17.19)",
        "2. Five Thesis Pillars & Live Verification Status",
        "3. Disconfirming Evidence & Thesis Kill-Switches",
        "4. Catalyst Calendar",
    ):
        if key in th_secs:
            add_section_h2(doc, key.split(". ", 1)[-1])
            render_markdown_body(doc, th_secs[key])

    # =========================================================================
    # SECTION 2: COMPANY 101 (SECTIONS 1–5 OF RESEARCH DOCUMENT + FIGURES 2–8)
    # =========================================================================
    add_section_h1(doc, "2. COMPANY OVERVIEW, BUSINESS MODEL & PRODUCTS (COMPANY 101)", page_break=True)

    # 2.1 Company Overview + Figure 2, 3, 4
    add_section_h2(doc, "2.1 Company Overview & Financial Scale")
    if "1. COMPANY OVERVIEW" in res_secs:
        render_markdown_body(doc, res_secs["1. COMPANY OVERVIEW"])
    add_figure(
        doc,
        "chart_02_revenue_and_growth.png",
        "Figure 2: Group Underlying Revenue & Annual Growth Trajectory (FY22A–FY30E)",
        "Rolls-Royce FY22–FY25 Annual Reports, H1 2026 Results, and draft financial model [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_03_revenue_by_product_stacked_area.png",
        "Figure 3: Underlying Revenue by Operating Division (FY22A–FY30E)",
        "Revenue Model tab (IFRS 8 segments); Civil, Defence, and Power Systems trajectories [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_04_revenue_by_geography_stacked_bar.png",
        "Figure 4: Revenue by Geographic Destination (FY22A–FY30E)",
        "Annual Report 2025 Note 2 geographic destination mix applied to model forecast [ASSUMPTION].",
    )

    # 2.2 Company History
    add_section_h2(doc, "2.2 Company History & Strategic Transformation")
    if "2. COMPANY HISTORY" in res_secs:
        render_markdown_body(doc, res_secs["2. COMPANY HISTORY"])

    # 2.3 Management & Governance
    add_section_h2(doc, "2.3 Management Team & Corporate Governance")
    if "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE" in res_secs:
        render_markdown_body(doc, res_secs["3. MANAGEMENT TEAM & CORPORATE GOVERNANCE"])

    # 2.4 Products & Services + Figures 5, 6, 7, 8
    add_section_h2(doc, "2.4 Products, Propulsion Franchises & Installed Base")
    if "4. PRODUCTS & SERVICES" in res_secs:
        render_markdown_body(doc, res_secs["4. PRODUCTS & SERVICES"])
    add_figure(
        doc,
        "chart_05_oe_vs_aftermarket_mix.png",
        "Figure 5: Original Equipment (OE) vs. Aftermarket Services Revenue Mix (FY22A–FY30E)",
        "Revenue Model tab; primary IFRS disclosures (FY22A–FY25A) and draft forecast [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_06_civil_efh_and_shop_visits.png",
        "Figure 6: Civil Aerospace Large EFH Recovery vs. LTSA Shop Visits (Time-on-Wing Inflection)",
        "H1 2026 Results Release, Nov 2026 Trading Update (10M26 EFH 114% of 2019), and draft model [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_07_trent_fleet_and_backlog.png",
        "Figure 7: Trent Widebody Installed Fleet & Firm Order Backlog by Engine Family (H1 2026)",
        "Rolls-Royce 2026 Half Year Results Supplementary Appendices (p. 8, released 2026-07-30).",
    )
    add_figure(
        doc,
        "chart_08_power_systems_backlog_surge.png",
        "Figure 8: Power Systems (mtu) AI Data Center Order Backlog & Revenue Expansion (FY22A–FY30E)",
        "Annual Report 2025, H1 2026 Results, Nov 2026 Trading Update (record £8.6B backlog), and draft model [ASSUMPTION].",
    )

    # 2.5 Customers & Go-To-Market
    add_section_h2(doc, "2.5 Customers, Backlog Visibility & Go-To-Market Economics")
    if "5. CUSTOMERS & GO-TO-MARKET" in res_secs:
        render_markdown_body(doc, res_secs["5. CUSTOMERS & GO-TO-MARKET"])

    # =========================================================================
    # SECTION 3: INDUSTRY, COMPETITIVE LANDSCAPE & TAM (SECTIONS 6–8)
    # =========================================================================
    add_section_h1(doc, "3. INDUSTRY LANDSCAPE, COMPETITIVE MOATS & TAM", page_break=True)

    add_section_h2(doc, "3.1 Industry Overview & Secular Structural Drivers")
    if "6. INDUSTRY OVERVIEW" in res_secs:
        render_markdown_body(doc, res_secs["6. INDUSTRY OVERVIEW"])

    add_section_h2(doc, "3.2 Competitive Landscape & Moat Positioning")
    if "7. COMPETITIVE LANDSCAPE" in res_secs:
        render_markdown_body(doc, res_secs["7. COMPETITIVE LANDSCAPE"])

    add_section_h2(doc, "3.3 Total Addressable Market (TAM) & Runway")
    if "8. MARKET OPPORTUNITY (TAM)" in res_secs:
        render_markdown_body(doc, res_secs["8. MARKET OPPORTUNITY (TAM)"])

    # =========================================================================
    # SECTION 4: FINANCIAL ANALYSIS & PROJECTION ASSUMPTIONS (FIGURES 9–16)
    # =========================================================================
    add_section_h1(doc, "4. FINANCIAL ANALYSIS & PROJECTION ASSUMPTIONS", page_break=True)

    if "2. FINANCIAL FORECAST SUMMARY & LTSA CASH FLOW NORMALIZATION" in val_secs:
        render_markdown_body(doc, val_secs["2. FINANCIAL FORECAST SUMMARY & LTSA CASH FLOW NORMALIZATION"])

    # Figures 9–11: Margins & EBITDA
    add_section_h2(doc, "4.1 Divisional Profitability, Operating Leverage & EBITDA Expansion")
    add_body_p(
        doc,
        "Rolls-Royce's margin transformation reflects structural pricing renegotiations across loss-making TotalCare "
        "contracts, commercial discipline on spare engine and parts pricing, £600M+ cumulative efficiency savings, and "
        "favourable mix shift toward AI data-center power generation in Power Systems. Group underlying gross margin "
        "expanded from 18.8% in FY2022 to 25.6% in FY2025 and reached 29.7% in H1 2026 (aided by £497M net Civil "
        "contractual margin improvements). Our base case models full-year FY2026E EBIT margin at 20.4% (£4,845M, "
        "inside raised £4.7B–£4.9B guidance) and expands gradually to 21.6% by FY2030E (£7,524M) as recurring Time-on-Wing "
        "cost reductions replace one-off contract catch-ups [ASSUMPTION]. Share-based compensation (£104M in FY2025; "
        "0.50% of revenue in forecast years) remains strictly expensed in EBIT and UFCF.",
    )
    add_figure(
        doc,
        "chart_09_divisional_margin_expansion.png",
        "Figure 9: Divisional Underlying Operating Margin Expansion (FY22A–H1 26A vs. 2028 Mid-Term Targets)",
        "Rolls-Royce FY2022–H1 2026 Results Releases and Feb/Jul 2026 Mid-Term Target Presentations.",
    )
    add_figure(
        doc,
        "chart_10_gross_and_ebit_margins.png",
        "Figure 10: Group Underlying Gross Margin & EBIT Margin Trajectory (FY22A–FY30E)",
        "Income Statement tab (FY22A–FY25A primary filings; FY26E–FY30E draft model [ASSUMPTION]).",
    )
    add_figure(
        doc,
        "chart_11_ebitda_and_margin.png",
        "Figure 11: Group Underlying EBITDA & Margin Progression (FY22A–FY30E)",
        "Income Statement tab; Share-Based Compensation strictly expensed in EBITDA [ASSUMPTION].",
    )

    # Figures 12–13: Cash Flow Quality (LTSA) & IFRS vs. Underlying Reconciliation
    add_section_h2(doc, "4.2 Free Cash Flow Quality, Civil LTSA Normalization & Statutory IFRS Bridge")
    add_body_p(
        doc,
        "Two accounting nuances are indispensable for institutional valuation of Rolls-Royce: (1) Civil Aerospace Long-Term "
        "Service Agreement (LTSA) deferred-revenue cash inflows, and (2) Statutory IFRS mark-to-market FX hedge volatility. "
        "Under TotalCare, airlines pay hourly flying-hour fees well ahead of heavy shop-visit costs; Civil Net LTSA balance "
        "inflows contributed £800M (FY22), £1,079M (FY23), £691M (FY24), and £572M (FY25) of cash flow. Because LTSA balance "
        "growth naturally moderates as installed fleet growth matures and shop visits track flight hours, our model explicitly "
        "fades Civil Net LTSA inflows from £940M (FY28E) to £680M (FY29E) and £440M (FY30E) [ASSUMPTION] so our DCF never "
        "extrapolates peak deferred-revenue inflows into perpetuity. Separately, Statutory IFRS net income (£5,841M in FY25 "
        "vs. £2,487M underlying) swings dramatically with non-cash fair value revaluations on the $22B GBP/USD hedge book "
        "(avg rate $1.33) and the £694M non-cash SMR deconsolidation gain in FY25; Underlying earnings provide the true "
        "operational run-rate while over-hedge cash settlements finished completely in H1 2026 (£27M final outflow).",
    )
    add_figure(
        doc,
        "chart_12_fcf_and_ltsa_decomposition.png",
        "Figure 12: Free Cash Flow Quality — Recurring Core FCF vs. Civil LTSA Cash Inflow (FY22A–FY30E)",
        "Cash Flow Statement tab; Civil LTSA inflows normalized downward post-FY28E [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_13_statutory_vs_underlying_bridge.png",
        "Figure 13: Underlying vs. Statutory IFRS Net Profit (FX Hedge Book Mark-to-Market Swings)",
        "Income Statement tab Section 2 & Rolls-Royce Annual Reports (Note 2 Reconciliations).",
    )

    # Figures 14–16: Scenarios, Fortress Balance Sheet & EPS/DPS
    add_section_h2(doc, "4.3 Scenario Architecture, Balance Sheet Fortress & Per-Share Compounding")
    add_body_p(
        doc,
        "Following rapid deleveraging from £3,251M reported net debt in FY2022 to £2,136M reported net cash in H1 2026 "
        "(£3,829M financial net cash excluding £1,656M IFRS 16 lease liabilities), S&P Global upgraded Rolls-Royce to "
        "A- (Stable) in September 2026. With gross debt to EBITDA below 0.8x and £2.5B in undrawn revolving credit facilities "
        "(maturing Dec 2030), management has pivoted aggressively to capital returns: resuming dividends at a 32% underlying "
        "payout (9.5p FY25; 6.0p H1 26 interim) and launching a £7B–£9B share buyback across 2026–2028 (including an "
        "accelerated £1.5B interim tranche running through February 2027). Combined with double-digit EBIT growth, steady "
        "share-count shrinkage drives Underlying Diluted EPS from 29.44p (FY25A) to 44.76p (FY26E) and 75.03p (FY30E) "
        "(20.6% 5-year EPS CAGR) [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_14_scenarios_ebit_and_fcf.png",
        "Figure 14: Scenario Analysis — Bear / Base / Bull Underlying EBIT & Free Cash Flow (FY26E–FY30E)",
        "Scenarios tab (Live Case 1 Bear, Case 2 Base, Case 3 Bull outputs) [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_15_net_cash_and_capital_return.png",
        "Figure 15: Balance Sheet Fortress (S&P A-) & Shareholder Capital Returns (FY22A–FY30E)",
        "Balance Sheet & Cash Flow Statement tabs; £7B–£9B 2026–2028 buyback + 32% dividend payout [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_16_eps_and_dps_trajectory.png",
        "Figure 16: Underlying Diluted EPS & Ordinary Dividend Per Share Trajectory (FY23A–FY30E)",
        "Income Statement tab; share count reflects executed and projected buyback cancellations [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 5: COMPREHENSIVE VALUATION ANALYSIS (FIGURES 17–22)
    # =========================================================================
    add_section_h1(doc, "5. COMPREHENSIVE VALUATION ANALYSIS", page_break=True)

    if "1. EXECUTIVE VALUATION SUMMARY" in val_secs:
        add_section_h2(doc, "5.1 Executive Valuation Summary & Dual-Currency Bridge")
        render_markdown_body(doc, val_secs["1. EXECUTIVE VALUATION SUMMARY"])

    if "3. WEIGHTED AVERAGE COST OF CAPITAL (GBP GROSS-CAPITALIZATION WACC)" in val_secs:
        add_section_h2(doc, "5.2 GBP Gross-Capitalization WACC Build (9.58%)")
        render_markdown_body(doc, val_secs["3. WEIGHTED AVERAGE COST OF CAPITAL (GBP GROSS-CAPITALIZATION WACC)"])

    if "4. DISCOUNTED CASH FLOW (DCF) VALUATION" in val_secs:
        add_section_h2(doc, "5.3 Discounted Cash Flow Valuation (Perpetuity Growth & Exit Multiple)")
        render_markdown_body(doc, val_secs["4. DISCOUNTED CASH FLOW (DCF) VALUATION"])

    add_figure(
        doc,
        "chart_28_dcf_sensitivity_heatmap.png",
        "Figure 17: Perpetuity DCF 5×5 Sensitivity Heatmap ($/RYCEY ADR & £/RR.L Share)",
        "DCF tab live 5×5 SUMPRODUCT sensitivity grid (Center: WACC 9.58%, g 3.00% = $13.48 / £10.29) [ASSUMPTION].",
    )
    add_figure(
        doc,
        "chart_29_dcf_value_bridge_waterfall.png",
        "Figure 18: Perpetuity DCF Enterprise-to-Equity Valuation Bridge (£84.1B Equity = £10.29 / $13.48)",
        "DCF tab rows 44–55; includes audited £732M Rolls-Royce SMR associate stake (FY25 Note 25) [ASSUMPTION].",
    )

    if "5. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)" in val_secs:
        add_section_h2(doc, "5.4 Comparable Company Analysis (9 Global Aerospace, Defense & Power Peers)")
        render_markdown_body(doc, val_secs["5. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)"], table_font_size=7.4)

    add_figure(
        doc,
        "chart_30_comps_margin_vs_multiple.png",
        "Figure 19: Comparable Companies Positioning — EBITDA Margin vs. EV/EBITDA Multiple",
        "Comparable Companies tab (yfinance live peer metrics as of 2026-11-27; RR.L on FY27E basis).",
    )
    add_figure(
        doc,
        "chart_31_peer_multiples_bar.png",
        "Figure 20: Peer Trading Multiples Comparison — EV/EBITDA & Forward P/E",
        "Comparable Companies tab (9 peers across Aero Propulsion, Defense & Power Generation as of 2026-11-27).",
    )

    if "6. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS" in val_secs:
        add_section_h2(doc, "5.5 Valuation Football Field Reconciliation & Scenario Synthesis")
        render_markdown_body(doc, val_secs["6. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS"])

    add_figure(
        doc,
        "chart_32_valuation_football_field.png",
        "Figure 21: Valuation Football Field & 12-Month Price Target Reconciliation",
        "Valuation Summary tab (Spot FX GBP/USD = 1.3107 as of 2026-11-27; draft model [ASSUMPTION]).",
    )
    add_figure(
        doc,
        "chart_33_scenario_implied_prices.png",
        "Figure 22: Bear / Base / Bull Implied Valuation & Probability-Weighted Expected Value",
        "Valuation Summary tab rows 30–33 (25% Bear / 50% Base / 25% Bull = $17.33 / £13.22) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 6: COMPREHENSIVE RISK ASSESSMENT (SECTION 9 OF RESEARCH DOC)
    # =========================================================================
    add_section_h1(doc, "6. COMPREHENSIVE RISK ASSESSMENT", page_break=True)
    if "9. RISK ASSESSMENT" in res_secs:
        render_markdown_body(doc, res_secs["9. RISK ASSESSMENT"])

    # =========================================================================
    # APPENDIX A: EXTENDED AUDITED FINANCIAL MODEL SCHEDULES (FY22A–FY30E)
    # =========================================================================
    add_section_h1(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL SCHEDULES (FY22A–FY30E)", page_break=True)
    add_body_p(
        doc,
        "All figures below are pulled directly from the audited, LibreOffice-recalculated workbook "
        "RYCEY_Financial_Model_2026-11-30.xlsx (Base Case, Case = 2; 1,398 live formulas, 0 errors, Balance Sheet check = 0.00 "
        "across all periods and Bear/Base/Bull cases). Currency: British Pounds Sterling (£ millions, except per-share pence).",
        font_size=8.8,
        italic=True,
        color=MUTED_RGB,
    )

    ann_cols = [3, 4, 5, 6, 8, 9, 10, 11, 12]
    yr_hdrs = ["Line Item (£M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w10 = [2.16] + [0.56] * 9
    r10 = set(range(1, 10))

    def pull_rows(ws, spec: list[tuple[str, int, str]]) -> list[list[str]]:
        out = []
        for label, r, kind in spec:
            vals = []
            for c in ann_cols:
                v = ws.cell(r, c).value
                if kind == "num":
                    vals.append(fmt_num(v, 0))
                elif kind == "dec1":
                    vals.append(fmt_num(v, 1))
                elif kind == "dec2":
                    vals.append(fmt_num(v, 2))
                elif kind == "pct":
                    vals.append(fmt_pct(v, 1))
                elif kind == "mult":
                    vals.append(fmt_mult(v, 2))
                else:
                    vals.append(str(v))
            out.append([label] + vals)
        return out

    # Table A1: Underlying Income Statement & Statutory Reconciliation
    a1_spec = [
        ("Underlying Revenue", 6, "num"),
        ("  YoY Growth (%)", 7, "pct"),
        ("Underlying Cost of Sales", 8, "num"),
        ("Underlying Gross Profit", 9, "num"),
        ("  Gross Margin (%)", 10, "pct"),
        ("Commercial & Administrative Costs", 11, "num"),
        ("Research & Development (P&L)", 12, "num"),
        ("Share of JVs & Associates", 13, "num"),
        ("Underlying Operating Profit (EBIT)", 14, "num"),
        ("  Underlying Operating Margin (%)", 15, "pct"),
        ("Underlying D&A (Memo)", 16, "num"),
        ("Underlying EBITDA", 17, "num"),
        ("  Underlying EBITDA Margin (%)", 18, "pct"),
        ("Share-Based Payments (Expensed)", 19, "num"),
        ("Underlying Net Financing Costs", 22, "num"),
        ("Underlying Profit Before Tax (PBT)", 23, "num"),
        ("Underlying Income Tax Expense", 24, "num"),
        ("Underlying Net Income (Shareholders)", 28, "num"),
        ("Weighted Avg Diluted Shares (M)", 31, "num"),
        ("Underlying Diluted EPS (GBp)", 33, "dec2"),
        ("Ordinary Dividend Per Share (GBp)", 34, "dec2"),
        ("Statutory IFRS Revenue", 38, "num"),
        ("Statutory IFRS Operating Profit", 40, "num"),
        ("Statutory IFRS Net Profit", 43, "num"),
    ]
    add_styled_table(
        doc,
        yr_hdrs,
        pull_rows(ws_is, a1_spec),
        col_widths=w10,
        right_align_cols=r10,
        bold_rows={0, 3, 8, 11, 17, 19},
        font_size=6.8,
        caption="Table A-1: Consolidated Income Statement — Underlying & Statutory IFRS Reconciliation (FY22A–FY30E)",
        source_note="Income Statement tab of RYCEY_Financial_Model_2026-11-30.xlsx (FY22A–FY25A primary filings; FY26E–FY30E [ASSUMPTION]).",
    )

    # Table A2: Divisional & Geographic Revenue Breakdown
    a2_spec = [
        ("Civil Aerospace", 6, "num"),
        ("Defence", 7, "num"),
        ("Power Systems", 8, "num"),
        ("All Other Businesses", 9, "num"),
        ("Total Underlying Revenue", 10, "num"),
        ("Original Equipment (OE) Revenue", 23, "num"),
        ("Aftermarket Services Revenue", 24, "num"),
        ("  Aftermarket Services Share (%)", 26, "pct"),
        ("Europe (incl. UK & Germany)", 30, "num"),
        ("North America", 31, "num"),
        ("Asia-Pacific", 32, "num"),
        ("Middle East", 33, "num"),
        ("Rest of World", 34, "num"),
    ]
    add_styled_table(
        doc,
        yr_hdrs,
        pull_rows(ws_rev, a2_spec),
        col_widths=w10,
        right_align_cols=r10,
        bold_rows={4},
        font_size=6.8,
        caption="Table A-2: Divisional, OE/Services & Geographic Revenue Breakdown (FY22A–FY30E)",
        source_note="Revenue Model tab (IFRS 8 Operating Segments & Annual Report 2025 Note 2 geographic destination mix) [ASSUMPTION].",
    )

    # Table A3: Cash Flow Statement & Civil LTSA Cash Quality Bridge
    a3_spec = [
        ("Net Income (Group)", 6, "num"),
        ("Share-Based Payments (SBC)", 7, "num"),
        ("Depreciation & Amortisation", 8, "num"),
        ("Other Non-Cash / Provisions / FX", 12, "num"),
        ("Civil Net LTSA Balance Cash Inflow", 14, "num"),
        ("Other Working Capital & Advances", 15, "num"),
        ("Net Cash from Operating Activities (CFO)", 16, "num"),
        ("CapEx — PP&E", 18, "num"),
        ("CapEx — Intangibles (Dev/Cert)", 19, "num"),
        ("Total Capital Expenditures", 20, "num"),
        ("Net Cash from Investing Activities (CFI)", 22, "num"),
        ("Debt Proceeds / (Repayments), Net", 23, "num"),
        ("IFRS 16 Lease Principal Payments", 24, "num"),
        ("Ordinary Dividends Paid", 26, "num"),
        ("Share Buybacks (Cancellations)", 27, "num"),
        ("Net Cash from Financing Activities (CFF)", 29, "num"),
        ("Ending Cash & Cash Equivalents", 32, "num"),
        ("Management Free Cash Flow (FCF)", 35, "num"),
        ("  Management FCF Margin (%)", 36, "pct"),
        ("Management FCF ex-Civil LTSA Inflow", 37, "num"),
        ("  Civil LTSA Share of FCF (%)", 38, "pct"),
    ]
    add_styled_table(
        doc,
        yr_hdrs,
        pull_rows(ws_cf, a3_spec),
        col_widths=w10,
        right_align_cols=r10,
        bold_rows={6, 9, 10, 15, 16, 17, 19},
        font_size=6.8,
        caption="Table A-3: Consolidated Cash Flow Statement & Civil LTSA Cash Quality Bridge (FY22A–FY30E)",
        source_note="Cash Flow Statement tab; FY22A–FY25A primary filings; FY26E–FY30E Base Case [ASSUMPTION].",
    )

    # Table A4: Consolidated Balance Sheet & Net Cash Reconciliation
    a4_spec = [
        ("Cash & Cash Equivalents", 6, "num"),
        ("Inventories", 7, "num"),
        ("Trade Receivables & Contract Assets", 8, "num"),
        ("Total Current Assets", 9, "num"),
        ("PP&E (Net)", 10, "num"),
        ("Right-of-Use Assets (IFRS 16)", 11, "num"),
        ("Goodwill & Other Intangibles", 13, "num"),
        ("Investments in JVs & SMR Associate", 14, "num"),
        ("DTA, Pension Surplus & Other NCA", 15, "num"),
        ("TOTAL ASSETS", 17, "num"),
        ("Current Financial Borrowings", 19, "num"),
        ("Current IFRS 16 Lease Liabilities", 20, "num"),
        ("Current Contract Liabilities (LTSA)", 22, "num"),
        ("Total Current Liabilities", 23, "num"),
        ("Non-Current Financial Borrowings", 24, "num"),
        ("Non-Current IFRS 16 Lease Liabilities", 25, "num"),
        ("Non-Current Contract Liabilities", 26, "num"),
        ("TOTAL LIABILITIES", 29, "num"),
        ("TOTAL EQUITY", 33, "num"),
        ("Balance Sheet Check (A - L&E)", 35, "dec2"),
        ("Total Financial Unsecured Debt", 38, "num"),
        ("Total IFRS 16 Lease Liabilities", 39, "num"),
        ("Total Gross Debt (Incl. Leases)", 40, "num"),
        ("Financial Net Cash / (Debt) ex-Leases", 41, "num"),
        ("Reported Net Cash / (Debt) incl. Leases", 42, "num"),
        ("Total Gross Debt / EBITDA (x)", 43, "mult"),
    ]
    # Note: row 12 is Goodwill, row 13 is Other Intangibles; compute combined cleanly
    a4_rows = pull_rows(ws_bs, a4_spec)
    # Fix Goodwill + Other Intangibles row (index 6) to sum R12 + R13
    a4_rows[6] = ["Goodwill & Other Intangibles"] + [
        fmt_num(float(ws_bs.cell(12, c).value or 0) + float(ws_bs.cell(13, c).value or 0), 0) for c in ann_cols
    ]
    add_styled_table(
        doc,
        yr_hdrs,
        a4_rows,
        col_widths=w10,
        right_align_cols=r10,
        bold_rows={3, 9, 13, 17, 18, 19, 22, 23, 24},
        font_size=6.8,
        caption="Table A-4: Consolidated Balance Sheet & Net Cash Reconciliation (Financial Debt vs. IFRS 16 Leases)",
        source_note="Balance Sheet tab; Balance Check = 0.00 across all historical & projected periods in Bear, Base, and Bull cases.",
    )

    # =========================================================================
    # APPENDIX B: PRIMARY DATA SOURCES & CLICKABLE HYPERLINKS
    # =========================================================================
    add_section_h1(doc, "APPENDIX B: PRIMARY DATA SOURCES & VERIFIED REFERENCES", page_break=True)
    add_body_p(
        doc,
        "Rolls-Royce Holdings plc is a UK FTSE 100 issuer listed on the London Stock Exchange (RR.L) with a 1:1 Level I "
        "USD ADR (RYCEY). As a non-SEC foreign issuer preparing UK-adopted IFRS financial statements in GBP, all historical "
        "financial data below was sourced directly from primary Rolls-Royce Investor Relations filings, London Stock Exchange "
        "RNS announcements, credit rating agency releases, UK sovereign yield benchmarks, and live market feeds as of 2026-11-27.",
        font_size=9.0,
    )

    sources = [
        (
            "1",
            "Trading Update — November 2026 (LSE RNS 8200C)",
            "2026-11-12",
            "Reaffirmed raised FY26 guidance (£4.7B–£4.9B EBIT, £3.8B–£4.0B FCF), £1.5B interim buyback, 10M26 Large EFH 114% of 2019, Power Systems record £8.6B backlog (+62% orders), S&P A- upgrade, SMR ČEZ 6-unit expansion",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/investors/rolls-royce-holdings-plc-trading-update-nov-2026.pdf",
        ),
        (
            "2",
            "Total Voting Rights (LSE RNS 4704B)",
            "2026-11-02",
            "Issued ordinary share capital of 8,269,220,864 shares as of 31 Oct 2026 (post-buybacks)",
            "https://www.londonstockexchange.com/en/news/article/RR./total-voting-rights/21d6-ed-18-bf-ba-4a469d",
        ),
        (
            "3",
            "2026 Half Year Results Press Release & Condensed IFRS Statements",
            "2026-07-30",
            "H1 2026 Revenue £11,279M, EBIT £2,534M (22.5%), FCF £1,964M, Net Cash £2,136M, Civil LTSA £10,435M, 6.0p interim dividend, raised FY26 guidance",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/investors/rr-holdings-plc-2026-half-year-results-press-release.pdf",
        ),
        (
            "4",
            "2026 Half Year Results — Supplementary Data Appendices",
            "2026-07-30",
            "$22B GBP/USD & $5B EUR/USD hedge books, FX achieved rates, completion of over-hedge cash settlements, Trent fleet (4,674) & orderbook (2,266)",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/investors/rr-holdings-plc-2026-half-year-results-appendices.pdf",
        ),
        (
            "5",
            "Rolls-Royce Holdings plc Annual Report 2025",
            "2026-03-01",
            "Audited FY2025/FY2024 IFRS Statements, Note 2 Geographic Revenue & £88.1B Backlog, Note 9 Employees (42,600), Note 19 Debt Maturities & £2.5B RCF, Note 26 SBC (£104M), Governance & UK Special Share",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/annual-report/2026/2025-annual-report-interactive.pdf",
        ),
        (
            "6",
            "2025 Full Year Results Press Release",
            "2026-02-26",
            "FY25 Revenue £20,059M, EBIT £3,462M (17.3%), FCF £3,270M, 9.5p dividend, £7B–£9B 2026–2028 buyback, upgraded 2028 targets, Note 25 SMR deconsolidation (£732M fair value, 57.8% stake)",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/investors/results/2025-full-year-results/rr-holdings-plc-2025-full-year-results-press-release.pdf",
        ),
        (
            "7",
            "2024 Full Year Results Press Release",
            "2025-02-27",
            "Audited FY2022–FY2024 Underlying & Statutory IFRS history, Large EFH progression (65% -> 88% -> 103%), Civil Net LTSA inflows, £9B UK MoD submarine contract",
            "https://www.rolls-royce.com/~/media/Files/R/Rolls-Royce/documents/investors/results/2024-full-year-results/rr-plc-holdings-2024-full-year-results-press-release.pdf",
        ),
        (
            "8",
            "Executive Leadership Team Biographies (Rolls-Royce IR)",
            "2026-11-30",
            "Verified career histories for Tufan Erginbilgic (CEO), Helen McCabe (CFO), Rob Watson, Adam Riddle, Jörg Stratmann, Chris Cholerton, Simon Burr",
            "https://www.rolls-royce.com/about/leadership/executive-leadership-team.aspx",
        ),
        (
            "9",
            "Trading Economics — UK 10-Year Gilt Yield Benchmark",
            "2026-11-30",
            "UK 10Y Gilt yield = 5.18% (5Y = 4.87%, 30Y = 5.65%) used as GBP CAPM Risk-Free Rate (Rf)",
            "https://tradingeconomics.com/united-kingdom/government-bond-yield",
        ),
        (
            "10",
            "yfinance Live Market & Global Peer Valuation Feed",
            "2026-11-27",
            "RR.L 1,310.0p, RYCEY $17.19, GBPUSD=X 1.310736, EURUSD=X 1.097213, 24M daily prices, and 9 global peer trading multiples (GE, SAF.PA, RTX, MTX.DE, MRO.L, BA.L, HWM, TDG, CMI)",
            "https://finance.yahoo.com/quote/RYCEY/",
        ),
    ]

    stbl = doc.add_table(rows=1 + len(sources), cols=4)
    stbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    stbl.autofit = False
    set_table_borders(stbl, color=BORDER_HEX, sz="4", inner_v=False, outer=False)
    sw = [0.35, 2.25, 0.85, 3.75]
    shdrs = ["#", "Document / Primary Source (Clickable Link)", "Date", "Key Data Extracted"]
    set_row_header(stbl.rows[0])
    set_row_cant_split(stbl.rows[0])
    for j, h in enumerate(shdrs):
        c = stbl.rows[0].cells[j]
        c.width = Inches(sw[j])
        set_cell_shading(c, NAVY_HEX)
        set_cell_margins(c, top=50, bottom=50, left=50, right=50)
        p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h); r.font.name = "Calibri"; r.font.size = Pt(8.0); r.bold = True; r.font.color.rgb = WHITE_RGB

    for i, (num, title, dt, desc, url) in enumerate(sources, start=1):
        row = stbl.rows[i]
        set_row_cant_split(row)
        bg = STRIPE_BG if i % 2 == 0 else "FFFFFF"
        for j, w in enumerate(sw):
            c = row.cells[j]
            c.width = Inches(w)
            set_cell_shading(c, bg)
            set_cell_margins(c, top=40, bottom=40, left=50, right=50)
            p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0)
            if j == 0:
                r = p.add_run(num); r.font.name = "Calibri"; r.font.size = Pt(7.8); r.bold = True
            elif j == 1:
                add_hyperlink(p, title, url, font_size=7.8, color_hex=NAVY_HEX)
            elif j == 2:
                r = p.add_run(dt); r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = MUTED_RGB
            else:
                r = p.add_run(desc); r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.color.rgb = DARK_RGB

    # =========================================================================
    # APPENDIX C: DISCLOSURES, ACCOUNTING BASIS & ANALYST SIGN-OFF
    # =========================================================================
    add_section_h1(doc, "APPENDIX C: DISCLOSURES, IMPORTANT DISCLAIMERS & REVIEW SIGN-OFF", page_break=False)

    add_callout_box(
        doc,
        "MANDATORY DRAFT STATUS & NON-ADVICE NOTICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This report is an internal draft staged for "
        "human equity research analyst review and supervisory approval. It does NOT constitute personalized investment advice, "
        "a solicitation, or an offer to buy or sell any security (including Rolls-Royce Holdings plc ordinary shares LSE: RR.L "
        "or American Depositary Receipts OTCMKTS: RYCEY). Do not distribute externally, publish, or execute trades based on this draft.",
        fill_hex=AMBER_BG,
        border_hex=AMBER_BORDER,
    )

    disclosures = [
        "**Accounting Basis (UK-Adopted IFRS vs. Non-GAAP Underlying Metrics):** Rolls-Royce prepares its consolidated financial statements in accordance with UK-adopted IFRS in British Pounds Sterling (GBP). Management also reports 'Underlying' revenue, operating profit, EPS, and Free Cash Flow, which exclude non-cash mark-to-market revaluations on the foreign-exchange hedge book and one-off disposal/DTA gains. Throughout this report and accompanying Excel model, Statutory IFRS and Underlying figures are explicitly labeled and reconciled. Share-Based Compensation (SBC) is strictly expensed in EBIT, EBITDA, and DCF Unlevered Free Cash Flow.",
        "**Forward Estimates & Labeling Convention:** All historical financials (FY2022A–H1 2026A) are verified against primary Rolls-Royce Investor Relations filings and London Stock Exchange RNS announcements. Forward projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and valuation targets represent internal draft analyst estimates labeled [ASSUMPTION]. Any unverified third-party data point, if present, is explicitly labeled [UNSOURCED].",
        "**Currency Conversion & ADR Mechanics:** Rolls-Royce's primary listing trades on the London Stock Exchange in Great British Pence (RR.L: 1,310.0p = £13.10 as of 2026-11-27). The US OTC ADR (RYCEY) represents a 1:1 ratio to ordinary shares and closed at $17.19 on 2026-11-27 (GBP/USD spot FX = 1.310736). Intrinsic valuation is modeled natively in GBP matching IFRS cash flows and converted to USD via live spot FX; FX volatility directly impacts USD ADR returns.",
        "**Standardized Rating Definitions:** BUY = implied 12-month price return >= +15.0%; HOLD = implied 12-month price return between -10.0% and +15.0%; SELL = implied 12-month price return <= -10.0%.",
        "**Conflict of Interest & Independence:** Prepared as an independent internal draft with zero investment banking, advisory, or corporate compensation relationship with Rolls-Royce Holdings plc.",
    ]
    for d in disclosures:
        add_bullet_p(doc, d, bullet="■ ", font_size=8.6, space_after=3.5)

    # Analyst Sign-Off Table
    sign_rows = [
        ["Lead Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Human Sign-Off"],
        ["Supervisory Analyst / Director of Research", "[SUPERVISORY REVIEW — PENDING]", "Pending Compliance Review"],
        ["Draft Staging Date / Valuation Cut-Off", "2026-11-30 / Market Close 2026-11-27", "[DATE — FINAL APPROVAL PENDING]"],
        ["Linked Audited Model Workbook", "RYCEY_Financial_Model_2026-11-30.xlsx", "1,398 Live Formulas | 0 Errors | BS Check 0.00"],
    ]
    add_styled_table(
        doc,
        ["Review Role / Governance Gate", "Assigned Reviewer / Reference", "Approval Status"],
        sign_rows,
        col_widths=[2.40, 2.70, 2.10],
        font_size=8.2,
        caption="Internal Draft Governance & Analyst Sign-Off Block",
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"Successfully assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
