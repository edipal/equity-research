#!/usr/bin/env python3
"""
Task 5 — Institutional Equity Research Initiation Report Assembler (.docx)
Dino Polska S.A. (WSE: DNP.WA) — Initiating Coverage (2026-11-30)

Programmatically builds:
  research/companies/DNP.WA/reports/DNP.WA_Initiation_Report_2026-11-30.docx

Integrates:
  - Audited Excel model (DNP.WA_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 1 Company Research Document (DNP.WA_Research_Document_2026-11-30.md)
  - Task 3 Valuation Analysis (DNP.WA_Valuation_Analysis_2026-11-30.md)
  - Living Investment Thesis (thesis.md)
  - All 20 Task 4 300-DPI PNG charts (<= 6.0" width)
  - Mandatory Disclosures & Important Disclaimers Appendix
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

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/DNP.WA")
MODEL_PATH = ROOT / "models" / "DNP.WA_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "DNP.WA_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports" / "DNP.WA_Valuation_Analysis_2026-11-30.md"
THESIS_MD = ROOT / "thesis.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "DNP.WA_Initiation_Report_2026-11-30.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_STEEL = "2E75B6"
HEX_SUBHDR = "D9E1F2"
HEX_ALT = "F4F7FA"
HEX_BORDER = "CBD5E1"
HEX_DARK = "1E293B"
HEX_MUTED = "595959"
HEX_RED_BG = "FEF2F2"
HEX_RED_TXT = "991B1B"
HEX_GOLD_BG = "FEF3C7"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_STEEL = RGBColor(0x2E, 0x75, 0xB6)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_RED = RGBColor(0x99, 0x1B, 0x1B)

DRAFT_BANNER = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)"

FIG_COUNTER = 0


def next_fig():
    global FIG_COUNTER
    FIG_COUNTER += 1
    return FIG_COUNTER


# ---------------------------------------------------------------------------
# XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_box_borders(table, color=HEX_NAVY, sz="8"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{HEX_BORDER}"/>'
        f'<w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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


def add_hyperlink(paragraph, text: str, url: str, font_size=9.0):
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
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(paragraph, text: str, base_size=9.5, base_color=RGB_DARK, base_bold=False):
    """Parse inline **bold**, *italic*, `code`, and [label](url) cleanly with zero raw markdown tokens left."""
    # First clean any stray markdown links or inline formatting
    # Split on markdown links [text](url) first
    link_pattern = re.compile(r"\[([^\]]+)\]\((https?://[^\)]+)\)")
    pos = 0
    for m in link_pattern.finditer(text):
        if m.start() > pos:
            _emit_formatted_chunk(paragraph, text[pos:m.start()], base_size, base_color, base_bold)
        add_hyperlink(paragraph, m.group(1), m.group(2), font_size=base_size)
        pos = m.end()
    if pos < len(text):
        _emit_formatted_chunk(paragraph, text[pos:], base_size, base_color, base_bold)


def _emit_formatted_chunk(paragraph, text: str, base_size, base_color, base_bold):
    # Remove backticks cleanly (keep inner text)
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    token_re = re.compile(r"(\*\*[^\*]+\*\*|\*[^\*]+\*)")
    parts = token_re.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            run = paragraph.add_run(part[1:-1])
            run.italic = True
            run.bold = base_bold
        else:
            # Strip any lone stray * or #
            clean = part.replace("**", "")
            run = paragraph.add_run(clean)
            run.bold = base_bold
        run.font.name = "Calibri"
        run.font.size = Pt(base_size)
        run.font.color.rgb = base_color


def add_section_h1(doc, title: str, page_break=True):
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph(style="Heading 1")
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    # Bottom border accent line under H1
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{HEX_NAVY}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY
    return p


def add_section_h2(doc, title: str):
    p = doc.add_paragraph(style="Heading 2")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.bold = True
    r.font.color.rgb = RGB_STEEL
    return p


def add_section_h3(doc, title: str):
    p = doc.add_paragraph(style="Heading 3")
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(10.2)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK
    return p


def add_body_p(doc, text: str, space_after=5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, bullet_char="• ", size=9.3, space_after=3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)
    return p


def add_chart_figure(doc, filename: str, title: str, source: str, width_in=5.85):
    fig_num = next_fig()
    img_path = CHARTS_DIR / filename
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(7)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r = cap_p.add_run(f"Figure {fig_num} - {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(1)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(1)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = RGB_MUTED


def add_styled_table(doc, headers, rows, col_widths=None, right_align_cols=None, bold_rows=None, font_size=8.0, caption=None, source=None):
    right_align_cols = set(right_align_cols or [])
    bold_rows = set(bold_rows or [])
    if caption:
        fig_num = next_fig()
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(7)
        cp.paragraph_format.space_after = Pt(2.5)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(f"Figure {fig_num} - {caption}")
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if j in right_align_cols:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Body rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_bold = i in bold_rows
        bg = HEX_SUBHDR if is_bold else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if j in right_align_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            add_rich_runs(p, str(val), base_size=font_size, base_color=RGB_NAVY if is_bold else RGB_DARK, base_bold=is_bold)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(7)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = RGB_MUTED
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
    return tbl


# ---------------------------------------------------------------------------
# Formatting Utilities for Excel Values
# ---------------------------------------------------------------------------
def f_num(v, dec=1, neg_paren=True):
    if v is None or v == "—":
        return "—"
    if isinstance(v, str):
        return v
    if neg_paren and v < 0:
        return f"({abs(v):,.{dec}f})"
    return f"{v:,.{dec}f}"


def f_int(v):
    if v is None or v == "—":
        return "—"
    if isinstance(v, str):
        return v
    return f"{int(round(v)):,}"


def f_pct(v, dec=1):
    if v is None or v == "—":
        return "—"
    if isinstance(v, str):
        return v
    return f"{v*100:.{dec}f}%"


def f_mult(v, dec=1):
    if v is None or v == "—":
        return "—"
    if isinstance(v, str):
        return v
    return f"{v:.{dec}f}x"


# ---------------------------------------------------------------------------
# Markdown Parser for Task 1 Research Document (Clean Native Word Conversion)
# ---------------------------------------------------------------------------
def render_markdown_section(doc, md_text: str, chart_hooks=None):
    """
    Convert markdown prose, headings (### / ####), bullets, and pipe tables into native Word styles.
    Zero raw markdown tokens remain. Inserts charts cleanly after matching subheadings via chart_hooks.
    """
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].rstrip()
        s = line.strip()
        if not s or s == "---":
            i += 1
            continue
        # Skip top-level H1 / H2 already handled by caller
        if s.startswith("## "):
            title = s[3:].strip()
            add_section_h2(doc, title)
            if title in chart_hooks:
                for ch in chart_hooks[title]:
                    add_chart_figure(doc, *ch)
            i += 1
            continue
        if s.startswith("### "):
            title = s[4:].strip()
            add_section_h3(doc, title)
            if title in chart_hooks:
                for ch in chart_hooks[title]:
                    add_chart_figure(doc, *ch)
            i += 1
            continue
        if s.startswith("#### "):
            title = s[5:].strip()
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(title)
            r.font.name = "Calibri"
            r.font.size = Pt(9.8)
            r.font.bold = True
            r.font.color.rgb = RGB_NAVY
            i += 1
            continue
        # Pipe Table
        if s.startswith("|") and i + 1 < n and re.match(r"^\|[\s:\-\|]+\|$", lines[i + 1].strip()):
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
            body = []
            bold_idx = set()
            for r_idx, rl in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in rl.strip("|").split("|")]
                while len(cells) < len(headers):
                    cells.append("")
                cells = cells[:len(headers)]
                if cells and cells[0].startswith("**") and cells[0].endswith("**"):
                    bold_idx.add(r_idx)
                body.append(cells)
            # Determine numeric right-aligned columns heuristically
            right_cols = set()
            for j in range(1, len(headers)):
                num_hits = sum(1 for r in body if re.match(r"^[\(\-\+\*]*[0-9PLN€\$]", r[j].replace("**", "").strip()))
                if body and num_hits >= max(1, int(len(body) * 0.55)):
                    right_cols.add(j)
            fs = 7.6 if len(headers) >= 7 else 8.2
            add_styled_table(doc, headers, body, right_align_cols=right_cols, bold_rows=bold_idx, font_size=fs)
            continue
        # Bullets (- or * or numbered 1.)
        m_bul = re.match(r"^[-•]\s+(.*)$", s)
        m_num = re.match(r"^(\d+\.)\s+(.*)$", s)
        if m_bul:
            add_bullet_p(doc, m_bul.group(1), bullet_char="• ")
            i += 1
            continue
        if m_num:
            add_bullet_p(doc, m_num.group(2), bullet_char=f"{m_num.group(1)} ")
            i += 1
            continue
        # Normal paragraph (coalesce consecutive plain lines)
        para_lines = [s]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if not nxt or nxt == "---" or nxt.startswith("#") or nxt.startswith("|") or re.match(r"^([-•]|\d+\.)\s+", nxt):
                break
            para_lines.append(nxt)
            i += 1
        joined = " ".join(para_lines)
        # Italic source lines
        if joined.startswith("*Source:") and joined.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(1)
            sp.paragraph_format.space_after = Pt(5)
            sr = sp.add_run(joined.strip("*"))
            sr.font.name = "Calibri"
            sr.font.size = Pt(8.0)
            sr.font.italic = True
            sr.font.color.rgb = RGB_MUTED
        else:
            add_body_p(doc, joined)


def extract_md_sections(md_path: Path):
    """Split a markdown file by top-level '## ' headers into {header_prefix: body_text}."""
    txt = md_path.read_text(encoding="utf-8")
    sections = {}
    cur_key = "__PREAMBLE__"
    buf = []
    for line in txt.splitlines():
        if line.startswith("## "):
            sections[cur_key] = "\n".join(buf).strip()
            cur_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[cur_key] = "\n".join(buf).strip()
    return sections


# ---------------------------------------------------------------------------
# Main Assembly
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

    res_secs = extract_md_sections(RESEARCH_MD)
    val_secs = extract_md_sections(VALUATION_MD)

    doc = Document()

    # Configure Margins & Default Normal Style (US Letter, 0.75" left/right = 7.0" usable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Dino Polska S.A. (WSE: DNP.WA) — Initiating Coverage  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = RGB_MUTED

        # Running Footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run(f"{DRAFT_BANNER}    |    Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")
        for r in fp.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(7.5)
            r.font.color.rgb = RGB_MUTED

        # First Page Footer
        f1 = sec.first_page_footer.paragraphs[0]
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_p1 = f1.add_run(f"{DRAFT_BANNER}  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Page 1")
        fr_p1.font.name = "Calibri"
        fr_p1.font.size = Pt(7.5)
        fr_p1.font.bold = True
        fr_p1.font.color.rgb = RGB_RED

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)
    normal_style.font.color.rgb = RGB_DARK

    # Key audited headline values from Excel
    cur_px = float(ws_dcf["C8"].value)           # 37.38
    pt_round = float(ws_val["C12"].value)        # 38.50
    pt_raw = float(ws_val["C11"].value)          # 38.62
    imp_ret = float(ws_val["C14"].value)         # 0.0300
    rating = str(ws_val["C15"].value)            # HOLD
    shares = float(ws_dcf["C11"].value)          # 980.40
    mktcap = float(ws_dcf["C14"].value)          # 36647.35
    ev_cur = float(ws_dcf["C20"].value)          # 36709.75
    net_debt = float(ws_dcf["C19"].value)        # 44.25
    wacc_val = float(ws_dcf["C21"].value)        # 0.0971
    g_val = float(ws_dcf["B43"].value)           # 0.0300
    low_52w = float(ws_dcf["C12"].value)         # 26.89
    hi_52w = float(ws_dcf["D12"].value)          # 42.67
    eurpln = float(ws_dcf["C13"].value)          # 4.4746

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Red Draft Banner Bar
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ban_cell = ban_tbl.cell(0, 0)
    ban_cell.width = Inches(7.0)
    set_cell_shading(ban_cell, HEX_RED_BG)
    set_cell_margins(ban_cell, top=35, bottom=35, left=70, right=70)
    bp = ban_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run(DRAFT_BANNER)
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = RGB_RED

    # Institutional Title Header Bar (Navy)
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_tbl.autofit = False
    c_l, c_r = hdr_tbl.cell(0, 0), hdr_tbl.cell(0, 1)
    c_l.width, c_r.width = Inches(4.7), Inches(2.3)
    for c in (c_l, c_r):
        set_cell_shading(c, HEX_NAVY)
        set_cell_margins(c, top=65, bottom=65, left=90, right=90)
    p_l = c_l.paragraphs[0]
    p_l.paragraph_format.space_before = Pt(0)
    p_l.paragraph_format.space_after = Pt(1)
    rl1 = p_l.add_run("INITIATING COVERAGE\n")
    rl1.font.name = "Calibri"
    rl1.font.size = Pt(8.5)
    rl1.font.bold = True
    rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = p_l.add_run("Dino Polska S.A. (WSE: DNP.WA)")
    rl2.font.name = "Calibri"
    rl2.font.size = Pt(15.5)
    rl2.font.bold = True
    rl2.font.color.rgb = RGB_WHITE

    p_r = c_r.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r.paragraph_format.space_before = Pt(0)
    p_r.paragraph_format.space_after = Pt(0)
    rr1 = p_r.add_run("Consumer Staples / Food Retail\n")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(8.5)
    rr1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rr2 = p_r.add_run("Poland | EU-IFRS (PLN)\nReport Date: 2026-11-30")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(8.5)
    rr2.font.bold = True
    rr2.font.color.rgb = RGB_WHITE

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    # Top 2-Column Tear-Sheet Grid: Left = Rating & Analyst Box | Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    remove_table_borders(top_tbl)
    # Enforce fixed column widths in Word/LibreOffice XML (1 inch = 1440 dxa)
    tblPr = top_tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10080" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblGrid = top_tbl._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="3744"/>'))
        tblGrid.append(parse_xml(f'<w:gridCol {nsdecls("w")} w:w="6336"/>'))
    tc_left, tc_right = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    tc_left.width, tc_right.width = Inches(2.60), Inches(4.40)
    tc_left._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="3744" w:type="dxa"/>'))
    tc_right._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="6336" w:type="dxa"/>'))
    set_cell_margins(tc_left, top=0, bottom=0, left=0, right=45)
    set_cell_margins(tc_right, top=0, bottom=0, left=45, right=0)

    # Nested Rating Box inside tc_left
    rbox = tc_left.add_table(rows=11, cols=2)
    rbox.autofit = False
    set_box_borders(rbox, color=HEX_NAVY, sz="8")
    rbox_data = [
        ("Rating:", f"{rating} (New)"),
        ("Price (2026-11-27):", f"PLN {cur_px:.2f}"),
        ("12M Price Target:", f"PLN {pt_round:.2f} ({imp_ret*100:+.1f}%)"),
        ("52-Week Range:", f"PLN {low_52w:.2f} – {hi_52w:.2f}"),
        ("Market Cap:", f"PLN {mktcap:,.1f}M"),
        ("Enterprise Value:", f"PLN {ev_cur:,.1f}M"),
        ("Net Debt (Q3 26A):", f"PLN {net_debt:.1f}M (0.02x)"),
        ("Diluted Shares:", f"{shares:.2f}M (10:1 Split)"),
        ("Dividend Yield:", "0.0% (100% Reinvest)"),
        ("EUR/PLN | PL 10Y:", f"{eurpln:.4f} | 6.11%"),
        ("Review Sign-Off:", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx, (k, v) in enumerate(rbox_data):
        row = rbox.rows[idx]
        prevent_row_split(row)
        c0, c1 = row.cells[0], row.cells[1]
        c0.width, c1.width = Inches(1.14), Inches(1.38)
        bg = HEX_GOLD_BG if idx in (0, 2) else (HEX_ALT if idx % 2 == 1 else "FFFFFF")
        set_cell_shading(c0, bg)
        set_cell_shading(c1, bg)
        set_cell_margins(c0, top=16, bottom=16, left=35, right=25)
        set_cell_margins(c1, top=16, bottom=16, left=20, right=35)
        pk = c0.paragraphs[0]
        pk.paragraph_format.space_after = Pt(0)
        rk = pk.add_run(k)
        rk.font.name = "Calibri"
        rk.font.size = Pt(7.3)
        rk.font.bold = True
        rk.font.color.rgb = RGB_NAVY if idx in (0, 2) else RGB_DARK
        pv = c1.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pv.paragraph_format.space_after = Pt(0)
        rv = pv.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(7.3 if idx != 10 else 6.4)
        rv.font.bold = idx in (0, 1, 2)
        rv.font.color.rgb = RGB_NAVY if idx in (0, 2) else RGB_DARK

    # Remove empty initial paragraph in tc_left
    tc_left.paragraphs[0]._element.getparent().remove(tc_left.paragraphs[0]._element)

    # Right cell: Figure 1 Stock Chart (sized cleanly inside fixed 4.40" cell with zero clipping)
    fig1_num = next_fig()
    p_fig1_t = tc_right.paragraphs[0]
    p_fig1_t.paragraph_format.space_before = Pt(0)
    p_fig1_t.paragraph_format.space_after = Pt(2)
    r_f1 = p_fig1_t.add_run(f"Figure {fig1_num} - Dino Polska (DNP.WA) 2-Year Share Price vs. MSCI Poland (EPOL)")
    r_f1.font.name = "Calibri"
    r_f1.font.size = Pt(8.0)
    r_f1.font.bold = True
    r_f1.font.color.rgb = RGB_NAVY
    p_fig1_img = tc_right.add_paragraph()
    p_fig1_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1_img.paragraph_format.space_before = Pt(0)
    p_fig1_img.paragraph_format.space_after = Pt(1)
    p_fig1_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.05))
    p_fig1_s = tc_right.add_paragraph()
    p_fig1_s.paragraph_format.space_before = Pt(0)
    p_fig1_s.paragraph_format.space_after = Pt(0)
    rs1 = p_fig1_s.add_run("Source: Yahoo Finance (2026-11-27 close); Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.")
    rs1.font.name = "Calibri"
    rs1.font.size = Pt(6.7)
    rs1.font.italic = True
    rs1.font.color.rgb = RGB_MUTED

    # Section Headline Bar on Page 1
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar_tbl.cell(0, 0)
    bc.width = Inches(7.0)
    set_cell_shading(bc, HEX_SUBHDR)
    set_cell_margins(bc, top=28, bottom=28, left=70, right=70)
    p_bar = bc.paragraphs[0]
    p_bar.paragraph_format.space_before = Pt(0)
    p_bar.paragraph_format.space_after = Pt(0)
    rb = p_bar.add_run("INITIATING COVERAGE — HOLD  |  PREMIER POLISH FREEHOLD COMPOUNDER FAIRLY VALUED AMID NEAR-TERM DEFLATION & WAGE HEADWINDS")
    rb.font.name = "Calibri"
    rb.font.size = Pt(8.3)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY

    # 4 Quantified Square-Bullet Highlights (Page 1)
    p1_bullets = [
        "**Initiating at HOLD with a PLN 38.50 12-Month Price Target (+3.0% Implied Return).** We initiate coverage on Dino Polska S.A. (WSE: DNP.WA), Poland's third-largest food retailer (3,283 stores at 30 Sep 2026; PLN 36.58B LTM revenue), with a HOLD rating. While Dino's freehold real estate moat (>90%–95% owned stores; PLN 11.14B net PP&E), vertically integrated Agro-Rydzyna meat supply (40.6%–42.1% fresh mix), and near-zero leverage (0.02x Net Debt/EBITDA) make it a premier European retail compounder, a +23%+ rally since August 2026 leaves shares at 14.0x LTM EV/EBITDA (11.1x FY27E) and 23.4x LTM P/E (18.1x FY27E)—fairly pricing in an FY27E–FY30E margin recovery.",
        "**Structural Polish White Space Drives +11.8% 5Y Revenue CAGR to PLN 58.7B by FY30E [ASSUMPTION].** National store density stands at 8.8 stores per 100k Poles vs. 20.5/100k in mature Wielkopolskie and just 2.7–5.7/100k across underpenetrated eastern/southern voivodeships. Modeling gradual rollout moderation from 395 net openings in FY26E to 180 in FY30E reaches 4,498 stores (+8.2% CAGR) while remaining below long-term domestic TAM (~4,800–5,500 stores), supported by 12 owned DCs (13th approved in Zawiercie) and 97.1% rooftop solar PV coverage (131 MW).",
        "**Near-Term Margin Trough (7.25% FY26E EBITDA) & Peak CapEx (~PLN 2.5B) Precede Major FCF Inflection.** Q3 2026 LfL slowed to +0.1% amid Polish food deflation (-0.6% GUS food CPI) and aggressive Biedronka/Lidl discounting, while union-driven raises lifted Q3 employee costs +22.1% YoY (compressing Q3 EBITDA margin -81 bps YoY to 7.75%). As statutory minimum-wage hikes cool to +3.0% (2026–2027) and one-off DRS recycling CapEx rolls off, we model EBITDA margin recovering +116 bps to 8.41% and Free Cash Flow surging from PLN 6M (FY26E) to PLN 2,857M (FY30E) [ASSUMPTION].",
        "**Blended PLN Valuation (WACC 9.71%) Balances DCF & Comps; Watch UOKiK & H1 2027 LfL Inflection.** Blending Perpetuity DCF (PLN 34.74 at 3.00% g, 40% wt), Exit-Multiple DCF (PLN 41.82 at 11.5x FY30E EBITDA, 30% wt), and Comps (PLN 40.58 at 12.0x FY27E EV/EBITDA, 30% wt) yields PLN 38.62 (rounded PLN 38.50; Bear PLN 27.01 / Bull PLN 49.30). Key risks include prolonged food deflation, store labor unionization, and the June 2026 UOKiK labor-market antitrust investigation. We await a pullback toward the low PLN 30s or confirmed H1 2027 LfL/margin inflection to upgrade.",
    ]
    for btxt in p1_bullets:
        p = add_bullet_p(doc, btxt, bullet_char="■ ", size=7.75, space_after=1.8)
        p.paragraph_format.line_spacing = 1.05

    # Compact Page 1 Financial & Valuation Summary Table (FY24A - FY28E)
    p1_cols = [4, 5, 6, 7, 8, 9]  # FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary (PLN M, EU-IFRS)", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E"]
    revs_p1 = [ws_is.cell(6, c).value for c in p1_cols]
    ebitdas_p1 = [ws_is.cell(17, c).value for c in p1_cols]
    eps_p1 = [ws_is.cell(30, c).value for c in p1_cols]
    p1_rows = [
        ["Ending Store Count"] + [f_int(ws_rev.cell(8, c).value) for c in p1_cols],
        ["Sales Revenue (PLN M)"] + [f_num(v, 1) for v in revs_p1],
        ["Revenue YoY Growth (%)"] + [f_pct(ws_is.cell(7, c).value, 1) for c in p1_cols],
        ["Gross Margin (%)"] + [f_pct(ws_is.cell(10, c).value, 1) for c in p1_cols],
        ["EBITDA (PLN M) / Margin (%)"] + [f"{f_num(ebitdas_p1[i], 0)} ({f_pct(ws_is.cell(18, p1_cols[i]).value, 1)})" for i in range(6)],
        ["Diluted EPS (PLN, Post-Split)"] + [f"{v:.2f}" for v in eps_p1],
        ["Free Cash Flow (CFO less CapEx)"] + [f_num(ws_cf.cell(17, c).value, 1) for c in p1_cols],
        ["P/E (x) / EV/EBITDA (x) @ PLN 37.38"] + [f"{cur_px/eps_p1[i]:.1f}x / {ev_cur/ebitdas_p1[i]:.1f}x" for i in range(6)],
    ]
    p1_tbl = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.14, 0.81, 0.81, 0.81, 0.81, 0.81, 0.81],
        right_align_cols={1, 2, 3, 4, 5, 6},
        bold_rows={1, 4, 5},
        font_size=7.1,
        source="Dino Polska Audited FY2024–FY2025 Consolidated FS & Q3 2026 Report (EU-IFRS); FY26E–FY28E internal draft model [ASSUMPTION]. Zero SBC/ESOP."
    )
    for row in p1_tbl.rows:
        for cell in row.cells:
            set_cell_margins(cell, top=18, bottom=18, left=42, right=42)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_h1(doc, "TABLE OF CONTENTS", page_break=True)
    p_toc_note = doc.add_paragraph()
    p_toc_note.paragraph_format.space_after = Pt(6)
    rt = p_toc_note.add_run("Dynamic Table of Contents (auto-populated on LibreOffice / Word field update):")
    rt.font.name = "Calibri"
    rt.font.size = Pt(8.5)
    rt.font.italic = True
    rt.font.color.rgb = RGB_MUTED

    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-2" \\h \\z \\u')

    add_section_h2(doc, "Report Roadmap & Coverage Architecture")
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet", "HOLD rating, PLN 38.50 12M Target (+3.0%), Figure 1 stock chart, 4 thesis bullets, financial snapshot"],
        ["Section 1", "Investment Thesis, Risks & Catalysts", "Falsifiable thesis, 5 core pillars, 10–12 balanced risks across 4 categories, living scorecard & catalyst calendar"],
        ["Section 2", "Company Overview (Company 101)", "Business model, freehold moat, Agro-Rydzyna, history, governance, management bios, industry & competition"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY22A–Q3 26A actuals, bottom-up store unit economics, IS/CF/BS tables, Bear/Base/Bull scenarios"],
        ["Section 4", "Valuation Analysis & Recommendation", "PLN-matched WACC (9.71%), Perpetuity & Exit-Multiple DCF, 5×5 sensitivities, 8-peer comps, Football Field"],
        ["Appendices", "Extended Notes, Sources & Disclosures", "Accounting reconciliations, dated clickable primary sources, mandatory regulatory & draft disclaimers"],
    ]
    add_styled_table(
        doc, ["Section", "Title", "Core Analytical Scope"], toc_rows,
        col_widths=[0.95, 2.15, 3.90], font_size=8.3
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, RISKS & CATALYSTS
    # =========================================================================
    add_section_h1(doc, "1. INVESTMENT THESIS, RISKS & CATALYSTS", page_break=True)
    add_section_h2(doc, "1.1 Core Investment Thesis (HOLD | 12M Target: PLN 38.50)")
    add_body_p(
        doc,
        "We initiate coverage of **Dino Polska S.A. (WSE: DNP.WA)** with a **HOLD** rating and a **12-month Price Target of PLN 38.50**, representing **+3.0% implied upside** (+3.3% unrounded vs. PLN 38.62 blended fair value) from the 2026-11-27 closing price of **PLN 37.38** (0.0% dividend yield; 100% organic capital reinvestment). Dino Polska is Poland's fastest-growing nationwide proximity supermarket chain, operating **3,283 stores** and **1,302k sqm** of selling area across all 16 Polish voivodeships as of 30 September 2026, generating **PLN 36,575.2M** in LTM revenue (+13.0% YoY) and **PLN 2,629.0M** in LTM EU-IFRS EBITDA (7.19% margin)."
    )
    add_body_p(
        doc,
        "Our neutral stance reflects a classic institutional tension between **exceptional long-term structural compounding** and **demanding near-term valuation amid cyclical operating pressure**. Fundamentally, Dino's >90%–95% freehold store ownership (PLN 11.14B net PP&E), vertically integrated Agro-Rydzyna meat plant (supporting a 40.6%–42.1% fresh-product sales mix), 97.1% rooftop solar PV penetration (131 MW), negative working capital flywheel (-16 to -20 day cash conversion cycle), and fortress balance sheet (PLN 44.3M Net Debt, 0.02x LTM EBITDA) are unmatched in European food retail. Yet following a +23%+ share-price rebound from August 2026 lows (PLN 26.89 52W low), the stock trades at **14.0x LTM EV/EBITDA (11.1x FY27E)** and **23.4x LTM P/E (18.1x FY27E)**—already discounting a smooth FY27E–FY30E margin recovery while Q3 2026 LfL hit a post-IPO low of **+0.1%** (Polish food CPI -0.6%), union-driven wage increases pushed Q3 employee costs up **+22.1% YoY**, FY26E CapEx peaked near **PLN 2.51B**, and the June 2026 **UOKiK** labor-market antitrust investigation remains unresolved."
    )

    add_section_h2(doc, "1.2 Five Structural Investment Pillars")
    pillars = [
        "**Pillar 1 — Multi-Year Polish White-Space Runway (3,283 to 4,498 Stores by YE30E) [ASSUMPTION]:** National density stands at 8.8 Dino stores per 100,000 Poles vs. 20.5/100k in mature Wielkopolskie and just 2.7–6.2/100k across eastern and southern Poland (Małopolskie 2.7, Podkarpackie 2.8, Podlaskie 4.9, Lubelskie 5.3, Mazowieckie 5.7). Even assuming annual openings moderate gradually from 395 (FY26E) to 180 (FY30E), Dino adds 1,465 net stores over FY26E–FY30E (+8.2% CAGR) while remaining below conservative equilibrium domestic TAM (~4,800–5,500 stores).",
        "**Pillar 2 — Standardized Freehold Real Estate Moat & Krot-Invest Build Factory:** Dino owns the land and modular ~400 sqm concrete-prefab building for >90%–95% of its stores, constructed at industrial speed (~11–13 weeks per store) via founder-affiliated general contractor Krot-Invest. Freehold ownership eliminates rent-indexation drag (IFRS 16 lease liabilities are just PLN 121.2M vs. multi-billion euro lease stacks at Biedronka and Żabka), underpins 97.1% rooftop PV deployment, and builds a hard-asset book floor of PLN 11.4/share.",
        "**Pillar 3 — Vertically Integrated Fresh-Food Engine (Agro-Rydzyna):** Wholly owned meat processor Agro-Rydzyna supplies fresh pork, beef, poultry, and traditional cold cuts to full-service staffed meat counters inside every Dino store. Fresh food represents 40.6%–42.1% of revenue, driving daily rural/small-town trip frequency and insulating gross margin (expanding from 23.1% in FY23A to 23.7% LTM Q3 26A and a projected 24.5% by FY30E [ASSUMPTION]).",
        "**Pillar 4 — Operating Leverage & Margin Recovery as Wage Inflation Cools:** Poland's statutory minimum wage jumped +19.6% (2023) and +19.4% (2024) before stepping down to +8.5% (2025), +3.0% (2026), and a proposed +3.0% (2027). While 2026 union-driven store pay raises temporarily lifted 9M 2026 personnel costs +22.2% YoY, normalizing wage growth paired with food-CPI recovery (+3.5%–4.0% LfL in FY27E–FY30E [ASSUMPTION]) supports +116 bps EBITDA margin expansion from 7.25% (FY26E trough) to 8.41% (FY30E).",
        "**Pillar 5 — Inflection into High Free Cash Flow Generation (PLN 6M FY26E to PLN 2.86B FY30E) [ASSUMPTION]:** FY2026E marks peak CapEx intensity (PLN 2,508M, 6.6% of sales) reflecting 395 openings, new DC expansion (13th DC in Zawiercie), and mandatory Deposit-Return System (DRS) bottle-recycling machines (PLN 100M+). As growth CapEx moderates from 6.6% to 2.7% of sales by FY30E, Free Cash Flow surges to PLN 2,857M (~7.8% FY30E FCF yield on current market cap), lifting Net Cash to PLN 7.23B and creating future capital-return or cross-border optionality.",
    ]
    for ptxt in pillars:
        add_bullet_p(doc, ptxt)

    add_chart_figure(
        doc, "chart_02_store_rollout_and_area.png",
        "Dino Polska Store Network Expansion & Total Selling Area (2016–2030E)",
        "Dino Polska Q3 2026 & FY2025 Presentations (p.4–5), Audited Annual Reports; FY26E–30E [ASSUMPTION]."
    )
    add_chart_figure(
        doc, "chart_06_regional_store_density_poland.png",
        "Poland Regional Store Density by Voivodeship — Structural White-Space Runway (30 Sep 2026)",
        "Dino Polska Q3 2026 Results Presentation (p.4, Regional Coverage map as of 30 Sep 2026); equilibrium TAM [ASSUMPTION]."
    )

    add_section_h2(doc, "1.3 Comprehensive Investment Risks & Disconfirming Evidence")
    add_body_p(
        doc,
        "In accordance with institutional analytical objectivity, we evaluate **10 key investment risks** across four categories (Company-Specific, Industry/Competitive, Financial/Regulatory, and Macroeconomic). Near-term disconfirming evidence is tangible: Q3 2026 LfL (+0.1%) lagged our prior structural trend, employee costs rose +22.1% YoY in Q3, and UOKiK's June 2026 dawn raids highlight governance and labor-relations friction."
    )
    risk_rows = [
        ["1. Store Labor Inflation & Unionization", "Company", "High / High", "OPZZ Konfederacja Pracy activism drove Q3 2026 personnel costs +22.1% YoY (11.6% of Q3 sales); sustained >12% wage ratio caps EBITDA margin <7.0% (Bear Case PLN 27.01)."],
        ["2. Key-Man & Governance Opacity", "Company", "Medium / Med", "Founder Tomasz Biernacki owns 51.16%, rarely speaks publicly, offers no formal multi-year guidance, and enforces 0% dividends; Krot-Invest related-party CapEx requires scrutiny."],
        ["3. Eastern Poland Site Cannibalization", "Company", "Medium / Med", "Pushing into lower-income rural eastern/southern regions with higher Eurocash/Stokrotka overlap could lift payback >6.5 yrs or push CapEx/store >PLN 6.0M."],
        ["4. Agro-Rydzyna Biosecurity / Supply Shock", "Company", "Medium / Low", "African Swine Fever (ASF) outbreaks or plant disruption at Agro-Rydzyna would directly hit Dino's 41% fresh-food traffic anchor and gross margin."],
        ["5. Prolonged Biedronka / Lidl Price War", "Industry", "High / High", "Aggressive hard-discounter promotions pushed Q3 2026 Polish food CPI to -0.6% and Dino LfL to +0.1%; every -100 bps LfL trims FY27E–30E EBITDA by ~PLN 110M–150M."],
        ["6. Żabka & E-Grocery Channel Substitution", "Industry", "Medium / Med", "Żabka's >11,000 franchised convenience stores and rapid Q-commerce growth compete for top-up baskets in suburban and semi-urban towns."],
        ["7. UOKiK Labor-Market Antitrust Probe", "Regulatory", "Med-High / Med", "June 2026 UOKiK raids into alleged no-poach/transport-contractor practices carry statutory fines up to 10% of turnover (base risk: PLN 300M–700M fine + governance de-rating)."],
        ["8. Polish Retail Sales Tax & DRS Friction", "Regulatory", "Medium / Med", "Poland's progressive retail tax (0.8%–1.4% above PLN 170M/mo turnover) and mandatory Oct 2025 DRS bottle-recycling investments (~PLN 100M+ in FY26E) pressure operating cash."],
        ["9. Reverse Factoring & Working Capital Risk", "Financial", "Medium / Low", "Trade payables (PLN 5.19B at YE25) include supplier reverse factoring; credit tightening or DPO compression (-10 days) would absorb ~PLN 700M–1.0B cash."],
        ["10. Higher-for-Longer Polish Sovereign Yields", "Macro", "Medium / Med", "Poland 10Y yield at 6.11% drives our 9.71% PLN WACC; every +50 bps WACC rise trims Perpetuity DCF value by ~PLN 2.67/share (-7.7%)."],
    ]
    add_styled_table(
        doc, ["Risk Factor", "Category", "Sev. / Prob.", "Mechanism, Quantified Exposure & Disconfirming Evidence"],
        risk_rows, col_widths=[1.55, 0.78, 0.82, 3.85], font_size=7.8,
        caption="Dino Polska Risk Matrix Across Four Institutional Risk Categories",
        source="Dino Polska FY2025 Activity Report (Ch. 3), Q3 2026 Report, UOKiK Jun 2026 notices, internal analysis."
    )

    add_section_h2(doc, "1.4 Upcoming 12-Month Catalysts & Upgrade / Downgrade Triggers")
    cat_rows = [
        ["Early Jan 2027", "Q4 / FY2026 Store Count ESPI Release", "Confirm FY26 net openings reach ~395 (~3,428 total stores) vs. 345 in FY25.", "Moderate (+/-3–5%)"],
        ["Jan 2027", "Poland Min. Wage (+3.0%) & Dec Food CPI", "Early signal on whether Polish food deflation bottoms and wage pressure cools.", "High (Macro)"],
        ["Late Mar 2027", "FY2026 Audited Annual Report & FY27 CapEx", "FY26 EBITDA margin (7.25% est.), Q4 LfL read, FY27 CapEx budget (<PLN 2.4B bullish).", "High (+/-8–12%)"],
        ["Early May 2027", "Q1 2027 Interim Results", "Easter basket effect, LfL vs. food CPI spread, employee cost growth <+15% YoY.", "High (+/-7–10%)"],
        ["H1 2027 (TBD)", "UOKiK Investigation Resolution / Update", "Formal charges vs. closure/settlement quantifies legal overhang.", "High (Asymmetric)"],
        ["Aug 2027", "H1 2027 Interim Report & DRS Completion", "Confirmation of EBITDA margin inflection >= 7.6% and working-capital FCF ramp.", "High"],
    ]
    add_styled_table(
        doc, ["Expected Date", "Catalyst / Event", "Key Analytical Focus", "Est. Impact"],
        cat_rows, col_widths=[1.05, 1.85, 3.10, 1.00], font_size=8.0,
        caption="12-Month Catalyst Calendar & Thesis Monitoring Milestones",
        source="Dino Polska IR Corporate Calendar, Polish GUS schedule, internal draft coverage tracker."
    )
    add_body_p(
        doc,
        "**Upgrade to BUY Criteria:** (1) Share price pullback to <= PLN 33.50 (>= +15% upside to our PLN 38.50 Base Target) with store rollout intact; OR (2) H1 2027 confirmation of LfL re-accelerating >= +4.0% alongside quarterly EBITDA margin recovering >= 7.8% and constructive UOKiK resolution. **Downgrade to SELL Criteria:** Two consecutive quarters of negative LfL (<0.0%) with EBITDA margin falling below 6.5% (Bear Case PLN 27.01) or an adverse UOKiK fine exceeding PLN 500M."
    )

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — FROM TASK 1 RESEARCH DOC)
    # =========================================================================
    add_section_h1(doc, "2. COMPANY OVERVIEW (COMPANY 101)", page_break=True)

    # Map Task 1 sections 1–8 seamlessly with inline charts (exact H2/H3 matches)
    t1_chart_hooks = {
        "Product Category Revenue Breakdown": [
            ("chart_03_revenue_by_product_stacked_area.png",
             "Consolidated Sales Revenue by Product Category (FY2022A–FY2030E)",
             "Dino Polska FY2023–FY2025 & Q3 2026 Presentations (p.6); FY26E–30E internal draft model [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png",
             "Disclosed Revenue by Geography & Operating Segment (FY2022A–FY2030E)",
             "Dino Polska FY2025 Consolidated FS Note 5 (IFRS 8: >99% domestic Poland retail + eZebra.pl); FY26E–30E [ASSUMPTION]."),
        ],
        "Key Product Differentiators & Unmonetized Levers": [
            ("chart_15_solar_pv_esg_rollout.png",
             "Rooftop Solar PV Deployment: Cost Hedge & ESG Leadership (FY2022A–FY2030E)",
             "Dino Polska FY2023–FY2025 & Q3 2026 Presentations (3,189 PV stores / 131 MW at Q3 2026); FY26E–30E [ASSUMPTION]."),
        ],
        "Macro Overlay: The 2024–2026 Disinflation, Price War & Wage-Shock Cycle": [
            ("chart_05_lfl_vs_polish_food_cpi.png",
             "Dino Polska Like-for-Like (LfL) Sales Growth vs. Polish Food & Headline Inflation",
             "Dino Polska FY2025 & Q3 2026 Presentations (p.6–7); Statistics Poland (GUS)."),
        ],
    }

    t1_order = [
        "1. COMPANY OVERVIEW",
        "2. COMPANY HISTORY",
        "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE",
        "4. PRODUCTS & SERVICES",
        "5. CUSTOMERS & GO-TO-MARKET",
        "6. INDUSTRY OVERVIEW",
        "7. COMPETITIVE LANDSCAPE",
        "8. MARKET OPPORTUNITY (TAM)",
    ]
    for sec_key in t1_order:
        if sec_key in res_secs:
            clean_title = re.sub(r"^\d+\.\s*", "", sec_key).title()
            add_section_h2(doc, f"2.{t1_order.index(sec_key)+1} {clean_title}")
            render_markdown_section(doc, res_secs[sec_key], chart_hooks=t1_chart_hooks)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_section_h1(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", page_break=True)

    add_section_h2(doc, "3.1 Historical Performance & Bottom-Up Unit Economics (FY2022A–Q3 2026A)")
    add_body_p(
        doc,
        "Between FY2022A and FY2025A, Dino Polska expanded consolidated sales revenue from **PLN 19,801.6M** to **PLN 33,634.2M** (+19.3% 3Y CAGR) and reached **PLN 36,575.2M** on an LTM Q3 2026A basis (+13.0% YoY). Growth was powered by two compounding engines: rapid standardized store expansion (**2,156** stores at YE2022 -> **3,033** at YE2025 -> **3,283** at 30 Sep 2026) and strong food-inflation-assisted Like-for-Like (LfL) sales growth (**+28.5%** in FY22, **+17.2%** in FY23, **+5.3%** in FY24, **+4.4%** in FY25). However, in 9M 2026, intensified Biedronka/Lidl price competition and Polish food deflation (-0.6% in Q3 2026) slowed Dino's LfL to **+1.4%** in 9M 2026 (**+0.1%** in Q3 2026), while employee benefit costs climbed from 10.8% of sales in FY22A to 12.9% in FY25A and +22.2% YoY in 9M 2026—compressing EU-IFRS EBITDA margin from **9.28%** (FY22A) to **7.57%** (FY25A) and **7.19%** (LTM Q3 26A). All per-share metrics below are strictly restated on the post-split **980.40M** diluted share count following the 10-for-1 stock split effective 31 July 2025."
    )

    # Full 9-Column Table Helper (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY29E, FY30E)
    full_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    full_hdrs = ["Line Item (PLN M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w11 = [1.80] + [0.52] * 10

    # Table 3A: Revenue & Unit Economics Build
    rev_rows = [
        ["Ending Store Count"] + [f_int(ws_rev.cell(8, c).value) for c in full_cols],
        ["Net New Store Openings"] + [f_int(ws_rev.cell(7, c).value) for c in full_cols],
        ["Total Selling Area ('000 sqm)"] + [f_num(ws_rev.cell(11, c).value, 0) for c in full_cols],
        ["Like-for-Like (LfL) Growth (%)"] + [f_pct(ws_rev.cell(13, c).value, 1) for c in full_cols],
        ["Core Rev / Avg Store (PLN M)"] + [f_num(ws_rev.cell(15, c).value, 2) for c in full_cols],
        ["Fresh Products Revenue"] + [f_num(ws_rev.cell(25, c).value, 0) for c in full_cols],
        ["Other Groceries Revenue"] + [f_num(ws_rev.cell(26, c).value, 0) for c in full_cols],
        ["Non-Grocery & Other (incl. eZebra)"] + [f_num(ws_rev.cell(27, c).value, 0) for c in full_cols],
        ["Total Consolidated Revenue"] + [f_num(ws_rev.cell(18, c).value, 0) for c in full_cols],
        ["Total Revenue YoY Growth (%)"] + [f_pct(ws_rev.cell(19, c).value, 1) for c in full_cols],
        ["Solar PV Stores / Capacity (MW)"] + [f"{f_int(ws_rev.cell(36, c).value)} / {ws_rev.cell(37, c).value:.0f}" for c in full_cols],
    ]
    add_styled_table(
        doc, full_hdrs, rev_rows, col_widths=w11, right_align_cols=set(range(1, 11)), bold_rows={0, 8},
        font_size=6.8, caption="Bottom-Up Store Network & Revenue Unit Economics Model (FY2022A–FY2030E)",
        source="Dino Polska Audited FS & Q3 2026 Report; DNP.WA_Financial_Model_2026-11-30.xlsx (Revenue Model tab) [ASSUMPTION]."
    )

    add_chart_figure(
        doc, "chart_07_revenue_and_growth.png",
        "Dino Polska Consolidated Sales Revenue & YoY Growth (FY2022A–FY2030E)",
        "Dino Polska FY2023–FY2025 Audited Consolidated FS (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "3.2 Consolidated Income Statement & Margin Pathway (FY2022A–FY2030E)")
    is_rows = [
        ["Sales Revenue"] + [f_num(ws_is.cell(6, c).value, 1) for c in full_cols],
        ["Cost of Sales"] + [f_num(ws_is.cell(8, c).value, 1) for c in full_cols],
        ["Gross Profit"] + [f_num(ws_is.cell(9, c).value, 1) for c in full_cols],
        ["Gross Margin (%)"] + [f_pct(ws_is.cell(10, c).value, 1) for c in full_cols],
        ["Sales & Marketing Expenses"] + [f_num(ws_is.cell(11, c).value, 1) for c in full_cols],
        ["General & Admin Expenses"] + [f_num(ws_is.cell(12, c).value, 1) for c in full_cols],
        ["Net Other Operating Inc./(Exp.)"] + [f_num(ws_is.cell(13, c).value, 1) for c in full_cols],
        ["Operating Profit (EBIT)"] + [f_num(ws_is.cell(14, c).value, 1) for c in full_cols],
        ["Memo: D&A (Embedded in OpEx)"] + [f_num(ws_is.cell(16, c).value, 1) for c in full_cols],
        ["EBITDA (EU-IFRS = EBIT + D&A)"] + [f_num(ws_is.cell(17, c).value, 1) for c in full_cols],
        ["EBITDA Margin (%)"] + [f_pct(ws_is.cell(18, c).value, 2) for c in full_cols],
        ["Net Financing Income / (Expense)"] + [f_num(ws_is.cell(21, c).value, 1) for c in full_cols],
        ["Profit Before Tax (EBT)"] + [f_num(ws_is.cell(22, c).value, 1) for c in full_cols],
        ["Income Tax Expense (19% CIT)"] + [f_num(ws_is.cell(23, c).value, 1) for c in full_cols],
        ["Net Profit (Parent Shareholders)"] + [f_num(ws_is.cell(28, c).value, 1) for c in full_cols],
        ["Diluted EPS (PLN, Post-Split)"] + [f"{ws_is.cell(30, c).value:.2f}" for c in full_cols],
        ["Memo: Employee Costs % Sales"] + [f_pct(ws_is.cell(39, c).value, 1) for c in full_cols],
    ]
    add_styled_table(
        doc, full_hdrs, is_rows, col_widths=w11, right_align_cols=set(range(1, 11)), bold_rows={0, 2, 7, 9, 14, 15},
        font_size=6.7, caption="Consolidated Income Statement (EU-IFRS, FY2022A–FY2030E, PLN Millions)",
        source="Dino Polska FY2023–FY2025 Audited FS & Q3 2026 Report; FY26E–30E internal draft model [ASSUMPTION]. Zero SBC."
    )

    add_chart_figure(
        doc, "chart_08_gross_and_ebitda_margins.png",
        "Profitability Trajectory: Gross Margin, EBITDA Margin & EBIT Margin (FY2022A–FY2030E)",
        "Dino Polska FY2023–FY2025 Audited Consolidated FS (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION]."
    )
    add_chart_figure(
        doc, "chart_09_ebitda_margin_cost_drivers.png",
        "Dino Operating Cost Intensity & Poland Statutory Minimum Wage Deceleration",
        "Dino Polska Consolidated FS Notes; Polish Council of Ministers statutory minimum wage decrees (2022–2027E)."
    )
    add_chart_figure(
        doc, "chart_10_net_income_and_eps.png",
        "Parent Net Profit & Post-Split Diluted EPS Trajectory (FY2022A–FY2030E)",
        "Dino Polska Consolidated FS (restated on 980.40M post-split shares); FY26E–FY30E internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "3.3 Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]")
    assump_bullets = [
        "**Store Rollout & TAM Moderation [ASSUMPTION]:** Following 256 openings in 9M 2026 and management's Q3 guidance for FY26 openings up 'in the teens %' YoY (~395 stores vs. 345 in FY25), we model gradual rollout moderation: **395 (FY26E) -> 350 (FY27E) -> 300 (FY28E) -> 240 (FY29E) -> 180 (FY30E)**, bringing YE2030E stores to **4,498** (1,792k sqm selling area) as national density approaches 12.0/100k.",
        "**Like-for-Like (LfL) Recovery [ASSUMPTION]:** We model FY26E LfL at **+1.5%** (tracking 9M actual +1.4% and Q3 +0.1% amid -0.6% Polish food CPI), followed by recovery to **+3.5% (FY27E)**, **+4.0% (FY28E)**, **+3.8% (FY29E)**, and **+3.5% (FY30E)** as Polish food inflation normalizes toward 2.5%–3.0% and Agro-Rydzyna fresh mix climbs from 41.0% to 42.0%.",
        "**Gross Margin & OpEx Leverage [ASSUMPTION]:** Purchasing scale (+45% more stores by FY30E) and Agro-Rydzyna integration drive +98 bps gross margin expansion from **23.52% (FY25A)** to **24.50% (FY30E)**. S&M expenses peak at **18.25%** of sales in FY26E (reflecting +22% YTD wage raises) before moderating to **17.05%** by FY30E as statutory minimum-wage hikes stay near +3.0%/yr—lifting EU-IFRS EBITDA margin from **7.25% (FY26E trough)** to **8.41% (FY30E)**.",
        "**CapEx Normalization & FCF Inflection [ASSUMPTION]:** Total cash CapEx peaks at **PLN 2,508M (6.60% of sales)** in FY26E (matching management's PLN 2.5B budget incl. DRS recycling machines and DC expansion) before declining to **5.50% (FY27E)**, **4.50% (FY28E)**, **3.50% (FY29E)**, and **2.70% (FY30E, PLN 1,586M)** as growth CapEx tapers toward maintenance CapEx (~1.2% of sales). Working capital retains its structural negative cash conversion cycle (**-20.5 days** by FY30E: DIO 46.0d, DSO 4.0d, DPO 70.5d).",
        "**Tax Rate, Capital Structure & Zero SBC [ASSUMPTION]:** Effective tax rate is modeled at Poland's **19.0%** statutory CIT (vs. 19.09% actual in FY25A). Dino maintains zero ESOP/SBC, zero dividends (100% reinvestment), and modest scheduled bank debt amortization, shifting from PLN 44.3M Net Debt (Q3 26A) to **PLN 7,233.5M Net Cash** by YE2030E.",
    ]
    for ab in assump_bullets:
        add_bullet_p(doc, ab)

    add_section_h2(doc, "3.4 Cash Flow Statement, CapEx Mix & Balance Sheet Highlights")
    cf_rows = [
        ["Net Profit (Consolidated)"] + [f_num(ws_cf.cell(6, c).value, 1) for c in full_cols],
        ["Depreciation & Amortization"] + [f_num(ws_cf.cell(7, c).value, 1) for c in full_cols],
        ["Net Working Capital & Other CFO"] + [f_num(
            (ws_cf.cell(8, c).value or 0) + (ws_cf.cell(9, c).value or 0) +
            (ws_cf.cell(10, c).value or 0) + (ws_cf.cell(11, c).value or 0), 1
        ) for c in full_cols],
        ["Operating Cash Flow (CFO)"] + [f_num(ws_cf.cell(12, c).value, 1) for c in full_cols],
        ["Cash CapEx (PP&E & Intangibles)"] + [f_num(ws_cf.cell(14, c).value, 1) for c in full_cols],
        ["  Est. Maintenance CapEx (~1.2% Rev)"] + [f_num(ws_cf.cell(30, c).value, 1) for c in full_cols],
        ["  Implied Growth CapEx"] + [f_num(ws_cf.cell(31, c).value, 1) for c in full_cols],
        ["Free Cash Flow (CFO - |CapEx|)"] + [f_num(ws_cf.cell(17, c).value, 1) for c in full_cols],
        ["FCF Margin (% of Revenue)"] + [f_pct(ws_cf.cell(18, c).value, 1) for c in full_cols],
        ["Cash Flow from Financing (CFF)"] + [f_num(ws_cf.cell(22, c).value, 1) for c in full_cols],
        ["Ending Cash & Equivalents"] + [f_num(ws_cf.cell(24, c).value, 1) for c in full_cols],
    ]
    add_styled_table(
        doc, full_hdrs, cf_rows, col_widths=w11, right_align_cols=set(range(1, 11)), bold_rows={3, 7, 10},
        font_size=6.8, caption="Consolidated Cash Flow Statement & CapEx Decomposition (FY2022A–FY2030E, PLN Millions)",
        source="Dino Polska Audited FS & Q3 2026 Report; DNP.WA_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION]."
    )

    add_chart_figure(
        doc, "chart_11_capex_growth_vs_maintenance.png",
        "Capital Expenditure Mix (Growth vs. Maintenance) & CapEx Intensity (FY2022A–FY2030E)",
        "Dino Polska Consolidated Cash Flow Statements; Maintenance/Growth split & FY26E–30E CapEx normalization [ASSUMPTION]."
    )
    add_chart_figure(
        doc, "chart_12_fcf_inflection_and_cfo.png",
        "Cash Flow Generation & Free Cash Flow Inflection (FY2022A–FY2030E)",
        "Dino Polska Consolidated Cash Flow Statements (EU-IFRS); FY26E–FY30E internal draft model [ASSUMPTION]."
    )

    bs_rows = [
        ["Property, Plant & Equipment (Net)"] + [f_num(ws_bs.cell(6, c).value, 0) for c in full_cols],
        ["Right-of-Use Assets (IFRS 16)"] + [f_num(ws_bs.cell(7, c).value, 0) for c in full_cols],
        ["Inventories"] + [f_num(ws_bs.cell(12, c).value, 0) for c in full_cols],
        ["Cash & Cash Equivalents"] + [f_num(ws_bs.cell(15, c).value, 0) for c in full_cols],
        ["TOTAL ASSETS"] + [f_num(ws_bs.cell(17, c).value, 0) for c in full_cols],
        ["Trade & Other Payables (incl. RF)"] + [f_num(ws_bs.cell(29, c).value, 0) for c in full_cols],
        ["Total Gross Debt (incl. IFRS 16)"] + [f_num(ws_bs.cell(46, c).value, 0) for c in full_cols],
        ["Total Equity (incl. NCI)"] + [f_num(ws_bs.cell(24, c).value, 0) for c in full_cols],
        ["Net Debt / (Net Cash)"] + [f_num(ws_bs.cell(47, c).value, 0) for c in full_cols],
        ["Cash Conversion Cycle (Days)"] + [f_num(ws_bs.cell(42, c).value, 1, neg_paren=False) for c in full_cols],
        ["ROIC (%) / ROE (%)"] + [f"{ws_bs.cell(50, c).value*100:.1f}% / {ws_bs.cell(49, c).value*100:.1f}%" for c in full_cols],
    ]
    add_styled_table(
        doc, full_hdrs, bs_rows, col_widths=w11, right_align_cols=set(range(1, 11)), bold_rows={4, 7, 8},
        font_size=6.8, caption="Consolidated Balance Sheet Highlights, Working Capital & Returns (FY2022A–FY2030E, PLN M)",
        source="Dino Polska Audited FS & Q3 2026 Report (BS Check = 0.00 across all periods & scenarios); FY26E–30E [ASSUMPTION]."
    )

    add_chart_figure(
        doc, "chart_13_working_capital_flywheel.png",
        "Negative Working Capital Flywheel: DIO, DSO, DPO & Cash Conversion Cycle (Days)",
        "Dino Polska Consolidated Balance Sheets (incl. reverse factoring in trade payables); FY26E–30E [ASSUMPTION]."
    )
    add_chart_figure(
        doc, "chart_14_balance_sheet_net_debt_ppe.png",
        "Freehold Real Estate Moat (Net PP&E) & De-Leveraging / Net Cash Accumulation",
        "Dino Polska Consolidated Balance Sheets (>90%–95% owned store estate); FY26E–30E [ASSUMPTION]."
    )
    add_chart_figure(
        doc, "chart_16_roic_and_roe_profile.png",
        "Capital Efficiency: ROIC vs. PLN WACC Value-Creation Spread & ROE (FY2022A–FY2030E)",
        "Dino Polska Consolidated FS; NOPAT / Invested Capital & PLN WACC (9.71%) from internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "3.5 Bear / Base / Bull Scenario Analysis (Verified Dynamic Model Toggle)")
    sc_rows = []
    for r in (20, 21, 22):
        sc_rows.append([
            str(ws_val.cell(r, 1).value),
            f_pct(ws_val.cell(r, 2).value, 0),
            f_int(ws_val.cell(r, 3).value),
            f_num(ws_val.cell(r, 4).value, 1),
            f_pct(ws_val.cell(r, 5).value, 2),
            f"PLN {ws_val.cell(r, 6).value:.2f}",
            f"{(ws_val.cell(r, 6).value/cur_px - 1)*100:+.1f}%",
            str(ws_val.cell(r, 8).value),
        ])
    sc_rows.append([
        "Probability-Weighted Expected Value", "100%", "—", "—", "—",
        f"PLN {ws_val['G23'].value:.2f}", f"{(ws_val['G23'].value/cur_px - 1)*100:+.1f}%",
        "Cross-check closely aligns with Base Target PLN 38.50 (HOLD)."
    ])
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "YE30E Stores", "FY30E Rev (PLN M)", "FY30E EBITDA Mgn", "Implied Price", "vs. Cur.", "Key Scenario Narrative [ASSUMPTION]"],
        sc_rows,
        col_widths=[1.15, 0.44, 0.60, 0.78, 0.65, 0.70, 0.56, 2.12],
        right_align_cols={1, 2, 3, 4, 5, 6}, bold_rows={1, 3}, font_size=7.4,
        caption="Bear / Base / Bull Scenario Matrix & Probability-Weighted Expected Value",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; verified via LibreOffice Case=1,2,3 toggle)."
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS & RECOMMENDATION
    # =========================================================================
    add_section_h1(doc, "4. VALUATION ANALYSIS & RECOMMENDATION", page_break=True)

    add_section_h2(doc, "4.1 PLN-Denominated WACC Build (Gross-Capitalization Weights)")
    add_body_p(
        doc,
        "Because 100% of Dino Polska's operating cash flows and WSE share trading are denominated in Polish Zloty (PLN), we construct a strictly **PLN-denominated WACC of 9.71%** using gross-capitalization weights (`E + D + P`, excluding NCI from parent WACC and deducting NCI explicitly in the enterprise-to-equity bridge). Critically, using a EUR or USD risk-free rate would artificially understate Dino's Polish cost of capital by 200–350 bps; anchoring `Rf` to the **6.11% Poland 10-Year Government Bond yield** (as of 2026-11-27) ensures strict currency consistency."
    )
    wacc_tbl_rows = [
        ["Poland 10-Year Government Bond Yield (Rf, PLN)", f_pct(ws_wacc["C6"].value, 2), "WorldGovernmentBonds / Investing.com PL 10Y yield as of 2026-11-27 (6.106%–6.111%)."],
        ["5-Year Monthly Blume-Adjusted Beta (vs. EPOL)", f"{ws_wacc['C7'].value:.2f}", "60M regression vs. EPOL raw 0.566 -> Blume 0.67×0.566 + 0.33 = 0.71."],
        ["Poland Equity Risk Premium (Mature + CRP)", f_pct(ws_wacc["C8"].value, 2), "[ASSUMPTION] 4.50% mature market ERP + 0.70% Poland CRP (S&P A- / Moody's A2)."],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f_pct(ws_wacc["C9"].value, 2), "Currency-matched PLN cost of equity."],
        ["Pre-Tax Cost of Debt (Kd, PLN WIBOR + Spread)", f_pct(ws_wacc["C12"].value, 2), "FY25 Activity Report Sec 4.10 (6.85% group benchmark) & Note 24 (WIBOR + 120 bps)."],
        ["Poland Statutory Corporate Tax Rate (CIT)", f_pct(ws_wacc["C13"].value, 2), "FY25 Consolidated FS Note 13.2 (statutory 19.0%; FY25A ETR = 19.09%)."],
        ["After-Tax Cost of Debt (Kd × (1 - T))", f_pct(ws_wacc["C14"].value, 2), "After-tax PLN cost of debt."],
        ["Gross-Cap Weights (Equity / Debt / Preferred)", f"{ws_wacc['C22'].value*100:.2f}% / {ws_wacc['C23'].value*100:.2f}% / 0.00%", "E = PLN 36,647.4M; Gross Debt D = PLN 820.5M (Bank 699.3M + Leases 121.2M); Sum = 100%."],
        ["CALCULATED PLN WACC", f_pct(ws_wacc["C30"].value, 2), "Cross-check: Dino FY25 Note 16 IAS 36 pre-tax WACC 9.19%; ours reflects Nov 2026 PL 10Y."],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source & Methodology Notes"], wacc_tbl_rows,
        col_widths=[2.45, 1.05, 3.50], right_align_cols={1}, bold_rows={3, 6, 8}, font_size=8.0,
        caption="PLN-Denominated Weighted Average Cost of Capital (WACC) Build",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (WACC tab); Market data as of 2026-11-27."
    )

    add_section_h2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Dual Sensitivity Matrices")
    add_body_p(
        doc,
        "Our 5-year explicit DCF (FY2026E–FY2030E) discounts unlevered free cash flows (UFCF) using the **mid-year convention** (`t - 0.5`) at **9.71% PLN WACC**, generating **PLN 5,316.0M** in PV of explicit UFCFs. We compute Terminal Value under two institutional methodologies: (1) **Perpetuity Growth (Primary, 40% weight)** at **g = 3.00%** (strictly <= 3.5% ceiling and consistent with Poland's ~2.5% NBP inflation target plus minimal mature volume growth), discounted mid-year (`t = 4.5`) to yield **PLN 34.74/share** (implying a conservative 8.8x FY30E exit EBITDA multiple); and (2) **Exit EV/EBITDA Multiple (30% weight)** at **11.5x FY30E EBITDA**, discounted strictly end-of-year (`t = 5.0`) to yield **PLN 41.82/share** (implying 4.5% perpetuity growth). **TV % of EV Diagnostic Disclosure:** Terminal Value represents **84.4%** of Perpetuity DCF EV (and **87.1%** of Exit-Multiple EV), above the 50%–70% mature-company benchmark. This is an authentic economic artifact of Dino's front-loaded store-rollout CapEx (~PLN 10.6B cumulative over FY26E–FY30E) suppressing explicit-period FCF prior to post-FY29E cash harvesting—we explicitly disclose this sensitivity rather than artificially tuning WACC or g."
    )

    # DCF UFCF & Bridge Table
    dcf_cols = [3, 4, 5, 6, 7]  # FY26E..FY30E on DCF tab (Col C=3..Col G=7)
    ufcf_rows = [
        ["Operating Profit (EBIT)"] + [f_num(ws_dcf.cell(29, c).value, 1) for c in dcf_cols] + ["—"],
        ["Less: Cash Taxes on EBIT (19.0%)"] + [f_num(ws_dcf.cell(30, c).value, 1) for c in dcf_cols] + ["—"],
        ["NOPAT"] + [f_num(ws_dcf.cell(31, c).value, 1) for c in dcf_cols] + ["—"],
        ["Plus: Depreciation & Amortization"] + [f_num(ws_dcf.cell(32, c).value, 1) for c in dcf_cols] + ["—"],
        ["Less: Capital Expenditures"] + [f_num(ws_dcf.cell(33, c).value, 1) for c in dcf_cols] + ["—"],
        ["Plus/(Less): NWC Cash Contribution"] + [f_num(ws_dcf.cell(34, c).value, 1) for c in dcf_cols] + ["—"],
        ["Unlevered Free Cash Flow (UFCF)"] + [f_num(ws_dcf.cell(35, c).value, 1) for c in dcf_cols] + [f_num(ws_dcf["H35"].value, 1)],
        ["Mid-Year Discount Factor (9.71%)"] + [f"{ws_dcf.cell(38, c).value:.3f}" for c in dcf_cols] + ["—"],
        ["PV of Explicit UFCF (PLN M)"] + [f_num(ws_dcf.cell(39, c).value, 1) for c in dcf_cols] + [f_num(ws_dcf["H39"].value, 1)],
    ]
    add_styled_table(
        doc, ["DCF Explicit UFCF Schedule (PLN M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum"],
        ufcf_rows, col_widths=[2.32, 0.78, 0.78, 0.78, 0.78, 0.78, 0.78],
        right_align_cols={1, 2, 3, 4, 5, 6}, bold_rows={2, 6, 8}, font_size=7.6,
        caption="Explicit 5-Year Unlevered Free Cash Flow (UFCF) Projection & Present Value (PLN M)",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case = 2) [ASSUMPTION]."
    )

    bridge_rows = [
        ["Terminal Parameter (g | Exit EV/EBITDA)", f_pct(ws_dcf["B43"].value, 2), f_mult(ws_dcf["C43"].value, 1)],
        ["Undiscounted Terminal Value (FY30E, PLN M)", f_num(ws_dcf["B44"].value, 1), f_num(ws_dcf["C44"].value, 1)],
        ["Terminal Value Discount Period (Years)", f"{ws_dcf['B45'].value:.1f} yrs (Mid-Yr)", f"{ws_dcf['C45'].value:.1f} yrs (Strict EOY)"],
        ["PV of Explicit UFCFs (FY26E–FY30E, PLN M)", f_num(ws_dcf["B46"].value, 1), f_num(ws_dcf["C46"].value, 1)],
        ["PV of Terminal Value (PLN M)", f_num(ws_dcf["B47"].value, 1), f_num(ws_dcf["C47"].value, 1)],
        ["Implied Enterprise Value (PLN M)", f_num(ws_dcf["B48"].value, 1), f_num(ws_dcf["C48"].value, 1)],
        ["Terminal Value % of EV (Diagnostic)", f_pct(ws_dcf["B49"].value, 1), f_pct(ws_dcf["C49"].value, 1)],
        ["Less: Financial Debt & IFRS 16 Leases (Q3 26A)", f_num(ws_dcf["B51"].value + ws_dcf["B52"].value, 1), f_num(ws_dcf["C51"].value + ws_dcf["C52"].value, 1)],
        ["Less: Preferred & Non-Controlling Interests", f_num(ws_dcf["B53"].value, 1), f_num(ws_dcf["C53"].value, 1)],
        ["Plus: Cash & Cash Equivalents (Q3 26A)", f_num(ws_dcf["B54"].value, 1), f_num(ws_dcf["C54"].value, 1)],
        ["Implied Equity Value (PLN M)", f_num(ws_dcf["B55"].value, 1), f_num(ws_dcf["C55"].value, 1)],
        ["IMPLIED SHARE PRICE (PLN / 980.40M Shares)", f"PLN {ws_dcf['B57'].value:.2f}", f"PLN {ws_dcf['C57'].value:.2f}"],
        ["Implied Upside / (Downside) vs. PLN 37.38", f"{ws_dcf['B58'].value*100:+.1f}%", f"{ws_dcf['C58'].value*100:+.1f}%"],
    ]
    add_styled_table(
        doc, ["Enterprise-to-Equity Valuation Bridge", "Perpetuity Growth (40% wt)", "Exit Multiple (30% wt)"],
        bridge_rows, col_widths=[3.40, 1.80, 1.80], right_align_cols={1, 2}, bold_rows={5, 10, 11}, font_size=7.9,
        caption="DCF Enterprise-to-Equity Valuation Bridge (PLN Millions, except per share)",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026A balance sheet as of 30 Sep 2026."
    )

    add_chart_figure(
        doc, "chart_28_dcf_sensitivity_heatmap.png",
        "Perpetuity DCF 5×5 Sensitivity Matrix — PLN WACC vs. Terminal Growth Rate (g)",
        "Audited DCF model (DNP.WA_Financial_Model_2026-11-30.xlsx, DCF tab rows 61–66; live Excel formulas) [ASSUMPTION]."
    )

    # Exit Multiple 5x5 Sensitivity Table (live values)
    s2_hdrs = ["WACC \\ Exit EV/EBITDA"] + [f"{ws_dcf.cell(70, c).value:.1f}x" for c in range(3, 8)]
    s2_rows = []
    for r in range(71, 76):
        s2_rows.append([f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [f"PLN {ws_dcf.cell(r, c).value:.2f}" for c in range(3, 8)])
    add_styled_table(
        doc, s2_hdrs, s2_rows, col_widths=[1.75] + [1.05] * 5, right_align_cols={1, 2, 3, 4, 5}, bold_rows={2},
        font_size=8.0, caption="Exit-Multiple DCF 5×5 Sensitivity Table — PLN WACC vs. FY30E Exit EV/EBITDA (Center: PLN 41.82)",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (DCF tab rows 70–75; strict EOY t=5.0 discounting) [ASSUMPTION]."
    )

    add_section_h2(doc, "4.3 Comparable Company Analysis (8 Polish, European & US Grocery Peers)")
    add_body_p(
        doc,
        "We benchmark Dino Polska against **eight public food retail peers**: two direct Polish peers (**Żabka Group `ZAB.WA`**, **Eurocash `EUR.WA`**), Poland's market leader via parent (**Jerónimo Martins / Biedronka `JMT.LS`**), four major European grocers (**Ahold Delhaize `AD.AS`**, **Tesco `TSCO.L`**, **J Sainsbury `SBRY.L`**, **Carrefour `CA.PA`**), and one scaled US peer (**Kroger `KR`**). Dino's operating profile sits in the top decile—delivering **+13.0% LTM revenue growth** vs. the **3.1% peer median** and **7.2% EBITDA margin** vs. the **5.4% peer median**, while carrying virtually zero financial leverage. Consequently, Dino warrants a structural multiple premium over mature Western European grocers (8.4x LTM EV/EBITDA median) and should trade broadly in line with Polish growth peer **Żabka** (12.3x LTM EV/EBITDA, 20.2x NTM P/E). Applying **12.0x FY27E EV/EBITDA** (range 10.5x–13.5x) yields **PLN 40.58/share** (30% weight); an un-weighted **20.0x FY27E P/E** cross-check implies **PLN 41.39/share**."
    )

    # Two-Part Comps Table (Operating + Valuation + Mandatory Max/75th/Median/25th/Min)
    comp_hdrs = ["Company (Ticker)", "Ccy", "YoY Rev Gr.", "Gross Mgn", "EBITDA Mgn", "EV/Rev (LTM)", "EV/EBITDA (LTM)", "P/E (LTM)", "Fwd P/E"]
    comp_rows = []
    for r_op, r_val in zip(range(6, 14), range(24, 32)):
        comp_rows.append([
            str(ws_comp.cell(r_op, 1).value),
            str(ws_comp.cell(r_op, 2).value).split("(")[-1].rstrip(")"),
            f_pct(ws_comp.cell(r_op, 4).value, 1),
            f_pct(ws_comp.cell(r_op, 6).value, 1),
            f_pct(ws_comp.cell(r_op, 8).value, 1),
            f_mult(ws_comp.cell(r_val, 7).value, 2),
            f_mult(ws_comp.cell(r_val, 8).value, 1),
            f_mult(ws_comp.cell(r_val, 9).value, 1),
            f_mult(ws_comp.cell(r_val, 10).value, 1),
        ])
    stat_pairs = [(15, 33, "Maximum"), (16, 34, "75th Percentile"), (17, 35, "Peer Median"), (18, 36, "25th Percentile"), (19, 37, "Minimum")]
    for r_op, r_val, lbl in stat_pairs:
        comp_rows.append([
            lbl, "—",
            f_pct(ws_comp.cell(r_op, 4).value, 1),
            f_pct(ws_comp.cell(r_op, 6).value, 1),
            f_pct(ws_comp.cell(r_op, 8).value, 1),
            f_mult(ws_comp.cell(r_val, 7).value, 2),
            f_mult(ws_comp.cell(r_val, 8).value, 1),
            f_mult(ws_comp.cell(r_val, 9).value, 1),
            f_mult(ws_comp.cell(r_val, 10).value, 1),
        ])
    comp_rows.append([
        "Dino Polska (DNP.WA) — Current", "PLN",
        f_pct(ws_comp.cell(20, 4).value, 1),
        f_pct(ws_comp.cell(20, 6).value, 1),
        f_pct(ws_comp.cell(20, 8).value, 1),
        f_mult(ws_comp.cell(38, 7).value, 2),
        f_mult(ws_comp.cell(38, 8).value, 1),
        f_mult(ws_comp.cell(38, 9).value, 1),
        f_mult(ws_comp.cell(38, 10).value, 1),
    ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.88, 0.42, 0.66, 0.66, 0.70, 0.68, 0.76, 0.62, 0.62],
        right_align_cols={2, 3, 4, 5, 6, 7, 8}, bold_rows={10, 13}, font_size=7.2,
        caption="Comparable Company Operating & Valuation Multiples (As of 2026-11-27 Close)",
        source="Yahoo Finance market data (2026-11-27); DNP.WA_Financial_Model_2026-11-30.xlsx (Comparable Companies tab). Dino Fwd P/E = FY27E audited model EPS (PLN 2.07; Yahoo pre-split forwardEps excluded)."
    )

    add_chart_figure(
        doc, "chart_17_peer_growth_vs_ebitda_margin.png",
        "Peer Operating Quality: LTM Revenue Growth vs. EBITDA Margin",
        "Yahoo Finance peer LTM financials (2026-11-27); Dino Polska Q3 2026 Report (EU-IFRS)."
    )
    add_chart_figure(
        doc, "chart_18_peer_valuation_multiples.png",
        "Peer Valuation Multiples — EV/EBITDA & Forward P/E Benchmarking",
        "Yahoo Finance market data (2026-11-27); Dino Polska FY27E metrics from internal draft model [ASSUMPTION]."
    )

    add_section_h2(doc, "4.4 Valuation Summary, Football Field & 12-Month Price Target")
    vs_rows = []
    for r in range(6, 11):
        vs_rows.append([
            str(ws_val.cell(r, 1).value),
            f"PLN {ws_val.cell(r, 2).value:.2f}",
            f"PLN {ws_val.cell(r, 3).value:.2f}",
            f"PLN {ws_val.cell(r, 4).value:.2f}",
            f_pct(ws_val.cell(r, 5).value, 0),
            f"PLN {ws_val.cell(r, 6).value:.2f}" if ws_val.cell(r, 5).value > 0 else "Cross-Check",
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    vs_rows.append([
        "Blended Fair Value (Unrounded)", f"PLN {ws_val['B11'].value:.2f}", f"PLN {ws_val['C11'].value:.2f}",
        f"PLN {ws_val['D11'].value:.2f}", "100%", f"PLN {ws_val['F11'].value:.2f}", f"{ws_val['G11'].value*100:+.1f}%",
    ])
    vs_rows.append([
        "12-MONTH PRICE TARGET (ROUNDED) — HOLD", "—", f"PLN {pt_round:.2f}", "—", "—",
        f"PLN {pt_round:.2f}", f"{imp_ret*100:+.1f}%",
    ])
    add_styled_table(
        doc, ["Valuation Methodology", "Low", "Base", "High", "Wt.", "Weighted", "vs. Cur."],
        vs_rows, col_widths=[2.62, 0.72, 0.74, 0.72, 0.48, 0.96, 0.76],
        right_align_cols={1, 2, 3, 4, 5, 6}, bold_rows={5, 6}, font_size=7.6,
        caption="Multi-Methodology Valuation Reconciliation & 12-Month Price Target (PLN / Share)",
        source="DNP.WA_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Target-implied FY27E multiples: 11.4x EV/EBITDA, 18.6x P/E."
    )

    add_chart_figure(
        doc, "chart_32_valuation_football_field.png",
        "Dino Polska (WSE: DNP.WA) — Multi-Methodology Valuation Football Field",
        "Audited Valuation Summary tab (DNP.WA_Financial_Model_2026-11-30.xlsx); Yahoo Finance 52W range as of 2026-11-27."
    )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    add_section_h1(doc, "APPENDIX A: ACCOUNTING & MODEL RECONCILIATION NOTES", page_break=True)
    app_a_bullets = [
        "**10-for-1 Stock Split Restatement (Effective 31 July 2025):** Dino Polska executed a 10-for-1 share split on 31 July 2025, expanding issued and fully diluted shares from 98,040,000 to **980,400,000** (par value PLN 0.01/share). Every historical EPS and share price metric across this report, the Excel workbook, and charts has been restated onto the consistent 980.40M post-split share basis.",
        "**EU-IFRS Accounting Standard & Non-GAAP Policy:** Dino Polska reports under EU-IFRS in Polish Zloty (PLN). EBITDA is defined consistently with management's IFRS filings as Operating Profit (EBIT) + Depreciation & Amortization (zero add-backs for stock-based compensation, restructuring, or store pre-opening costs). Dino Polska has no ESOP or equity incentive plan (SBC = PLN 0.0M).",
        "**IFRS 16 Lease Liabilities & Equity Bridge Integrity:** Because >90%–95% of Dino's store estate is freehold owned, IFRS 16 lease liabilities are modest (**PLN 121.2M** at 30 Sep 2026). We include IFRS 16 leases transparently inside Gross Debt (`PLN 699.3M` bank loans + `PLN 121.2M` leases = `PLN 820.5M`, matching management's Net Debt disclosure of `PLN 44.3M` after deducting `PLN 776.2M` cash) and ensure zero double-counting in UFCF.",
        "**Market Vendor Data Adjustment Note:** Yahoo Finance's raw `DNP.WA` feed reports an unadjusted pre-split consensus `forwardEps` of `18.18` (producing a distorted `2.06x` forward P/E). Our Comparable Companies tab and report explicitly override this vendor defect with our audited post-split FY2027E EPS (`PLN 2.07`, yielding an accurate **18.1x FY27E P/E**).",
        "**Non-Controlling Interests (eZebra.pl):** Dino Polska acquired 75% of eZebra.pl Sp. z o.o. in August 2024; the remaining 25% minority interest (`PLN 18.1M` book value at 30 Sep 2026) is deducted in our Enterprise-to-Equity bridge and excluded from parent WACC.",
    ]
    for b in app_a_bullets:
        add_bullet_p(doc, b)

    add_section_h1(doc, "APPENDIX B: DATA SOURCES & REFERENCES", page_break=False)
    add_body_p(
        doc,
        "All historical financial metrics in this draft are verified from primary public filings published by Dino Polska S.A. on the Warsaw Stock Exchange (ESPI) and Dino Polska Investor Relations, supplemented by live market data as of the 2026-11-27 close."
    )
    sources_list = [
        ("Dino Polska S.A. — Q3 2026 Consolidated Quarterly Report & Results Presentation (published 2026-11-05): ", "Dino Polska Periodic Reports (grupadino.pl)", "https://grupadino.pl/en/periodic-reports/"),
        ("Dino Polska S.A. — H1 2026 Condensed Consolidated Half-Year Report (published 2026-08-20): ", "Dino Polska Periodic Reports (grupadino.pl)", "https://grupadino.pl/en/periodic-reports/"),
        ("Dino Polska S.A. — FY2025 Audited Consolidated Financial Statements, Activity Report & Presentation (approved 2026-03-26): ", "Dino Polska Investor Relations (grupadino.pl)", "https://grupadino.pl/en/presentations/"),
        ("Dino Polska S.A. — FY2024 & FY2023 Audited Consolidated Financial Statements & Activity Reports (Apr 2025 / Mar 2024): ", "Dino Polska Periodic Reports (grupadino.pl)", "https://grupadino.pl/en/periodic-reports/"),
        ("Market Prices, 52-Week Range, FX Rates (EUR/PLN 4.4746, USD/PLN 4.0777) & Peer Comps (as of 2026-11-27 close): ", "Yahoo Finance (WSE: DNP.WA)", "https://finance.yahoo.com/quote/DNP.WA/"),
        ("Poland 10-Year Government Bond Yield (Rf = 6.11% as of 2026-11-27): ", "WorldGovernmentBonds — Poland 10Y Yield", "https://www.worldgovernmentbonds.com/bond-historical-data/poland/10-years/"),
        ("Poland Consumer Price Index (CPI) & Food Inflation Releases (2022–Q3 2026): ", "Statistics Poland (GUS)", "https://stat.gov.pl/en/"),
        ("Country Risk Premium & Equity Risk Premium Framework (Poland S&P A- / Moody's A2): ", "Aswath Damodaran Country Risk Dataset (NYU Stern)", "https://pages.stern.nyu.edu/~adamodar/"),
        ("Polish Antitrust & Labor-Market Proceedings Notices (June 2026): ", "Office of Competition and Consumer Protection (UOKiK)", "https://uokik.gov.pl/en/"),
    ]
    for prefix, link_text, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_after = Pt(3)
        rb = p.add_run("• ")
        rb.font.name = "Calibri"
        rb.font.size = Pt(8.8)
        rb.font.bold = True
        rb.font.color.rgb = RGB_NAVY
        r1 = p.add_run(prefix)
        r1.font.name = "Calibri"
        r1.font.size = Pt(8.8)
        r1.font.color.rgb = RGB_DARK
        add_hyperlink(p, link_text, url, font_size=8.8)

    add_section_h1(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", page_break=False)
    disc_tbl = doc.add_table(rows=1, cols=1)
    disc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = disc_tbl.cell(0, 0)
    dc.width = Inches(7.0)
    set_cell_shading(dc, HEX_RED_BG)
    set_box_borders(disc_tbl, color=HEX_RED_TXT, sz="8")
    set_cell_margins(dc, top=65, bottom=65, left=85, right=85)
    dp = dc.paragraphs[0]
    dp.paragraph_format.space_after = Pt(4)
    dr1 = dp.add_run("DRAFT STATUS NOTICE — INTERNAL ANALYST REVIEW ONLY\n")
    dr1.font.name = "Calibri"
    dr1.font.size = Pt(9.5)
    dr1.font.bold = True
    dr1.font.color.rgb = RGB_RED
    dr2 = dp.add_run(
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). This document is an unapproved internal "
        "equity research draft generated with AI assistance and has NOT been reviewed, verified, or signed off by a "
        "licensed equity research analyst or supervisory analyst. It may not be distributed externally, relied upon "
        "for trading decisions, or published without full independent human analyst verification and compliance approval."
    )
    dr2.font.name = "Calibri"
    dr2.font.size = Pt(8.5)
    dr2.font.color.rgb = RGB_DARK

    add_body_p(
        doc,
        "**Not Investment Advice / No Solicitation:** This draft is prepared solely for internal analytical evaluation and does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security. Past performance is not indicative of future results. Investing in non-US / Polish equities entails additional risks including foreign exchange volatility (PLN), regulatory changes, sovereign yield fluctuations, and market liquidity risks.",
        size=8.6
    )
    add_body_p(
        doc,
        "**Data Verification, [ASSUMPTION] & [UNSOURCED] Methodology Disclosure:** Historical financial figures are extracted from primary EU-IFRS filings published by Dino Polska S.A. (FY2023–FY2025 Audited Annual Reports, H1 2026 and Q3 2026 Interim Reports) and live market data as of 2026-11-27. All forward projections (FY2026E–FY2030E), unit-economics drivers, WACC inputs, terminal growth rates, exit multiples, and scenario weights represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review. Any figure that cannot be verified from a primary source is explicitly labeled [UNSOURCED].",
        size=8.6
    )
    add_body_p(
        doc,
        "**Standardized Rating Thresholds:** BUY = 12-month expected return >= +15.0%; HOLD = 12-month expected return between -10.0% and +15.0%; SELL = 12-month expected return <= -10.0%.",
        size=8.6
    )

    sign_rows = [
        ["Lead Covering Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "Pending Sign-Off"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "Pending Sign-Off"],
        ["Compliance / Distribution Clearance", "INTERNAL DRAFT ONLY — DO NOT DISTRIBUTE", "[DATE]"],
    ]
    add_styled_table(
        doc, ["Review Role", "Sign-Off Placeholder", "Status / Date"], sign_rows,
        col_widths=[2.20, 3.30, 1.50], font_size=8.2
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(OUT_DOCX))
    print(f"SUCCESS: Wrote {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes) | Total Figures/Tables: {FIG_COUNTER}")


if __name__ == "__main__":
    build_report()
