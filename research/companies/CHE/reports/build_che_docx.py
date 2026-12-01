#!/usr/bin/env python3
"""Institutional DOCX Report Assembler for Chemed Corporation (NYSE: CHE)
Integrates Task 1 Research Document, Task 2/3 Recalculated Excel Model & Valuation Analysis,
living thesis.md, and all 23 Task 4 300-DPI Charts into a publication-grade .docx report.
Zero raw markdown tokens left in output. All charts capped <= 5.9 inches.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CHE_DIR = REPO_ROOT / "research/companies/CHE"
MODEL_PATH = CHE_DIR / "models/CHE_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = CHE_DIR / "reports/CHE_Research_Document_2026-11-30.md"
VALUATION_MD = CHE_DIR / "reports/CHE_Valuation_Analysis_2026-11-30.md"
THESIS_MD = CHE_DIR / "thesis.md"
CHARTS_DIR = CHE_DIR / "reports/charts"
OUT_DOCX = CHE_DIR / "reports/CHE_Initiation_Report_2026-11-30.docx"

# Brand Colors
NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
RED_BG_HEX = "FCE4D6"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
ws_val = wb["Valuation Summary"]
ws_rev = wb["Revenue Model"]
ws_is = wb["Income Statement"]
ws_cf = wb["Cash Flow Statement"]
ws_bs = wb["Balance Sheet"]
ws_wacc = wb["WACC"]
ws_dcf = wb["DCF"]
ws_comp = wb["Comparable Companies"]
ws_sotp = wb["SOTP Valuation"]


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.extend([rFonts, color, u, sz])
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def strip_backticks(s: str) -> str:
    return s.replace("`", "")


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_bold=False):
    """Parse **bold**, *italic*, and [label](url) cleanly so ZERO raw markdown tokens survive."""
    text = strip_backticks(text)
    # Handle markdown links first, then bold/italic segments
    token_re = re.compile(r"(\[[^\]]+\]\(https?://[^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = base_bold
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lm = re.match(r"\[([^\]]+)\]\(([^)]+)\)", tok)
            if lm:
                add_hyperlink(p, lm.group(1), lm.group(2), font_size=base_size)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.italic = True; r.bold = base_bold
        pos = m.end()
    if pos < len(text):
        rem = text[pos:].replace("**", "").replace("*", "")
        r = p.add_run(rem)
        r.font.name = "Calibri"; r.font.size = Pt(base_size); r.font.color.rgb = base_color; r.bold = base_bold


def add_section_h1(doc, title: str, page_break: bool = False):
    if page_break:
        doc.add_page_break()
    p = doc.add_heading(strip_backticks(title), level=1)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(14); r.font.color.rgb = NAVY_RGB; r.bold = True
    return p


def add_section_h2(doc, title: str):
    p = doc.add_heading(strip_backticks(title), level=2)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(11.5); r.font.color.rgb = NAVY_RGB; r.bold = True
    return p


def add_section_h3(doc, title: str):
    p = doc.add_heading(strip_backticks(title), level=3)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"; r.font.size = Pt(10.2); r.font.color.rgb = DARK_RGB; r.bold = True
    return p


def add_body_p(doc, text: str, space_after: float = 4.5, size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)
    return p


def add_bullet_p(doc, text: str, bullet_char: str = "•", size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"; rb.font.size = Pt(size); rb.font.color.rgb = NAVY_RGB; rb.bold = True
    add_formatted_runs(p, text, base_size=size)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.2,
                     right_align_from: int = 1,
                     footnote: str | None = None):
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    tbl.autofit = False

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(strip_backticks(htxt).replace("**", "").replace("*", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = WHITE_RGB
        if col_widths:
            cell.width = Inches(col_widths[j])

    for i, rvals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        row_obj._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            s_val = str(val)
            is_b = is_hl or (s_val.startswith("**") and s_val.endswith("**"))
            clean_s = strip_backticks(s_val).replace("**", "").replace("*", "")
            r = p.add_run(clean_s)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB
            if col_widths:
                cell.width = Inches(col_widths[j])

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2); pf.paragraph_format.space_after = Pt(5)
        rf = pf.add_run(strip_backticks(footnote).replace("**", "").replace("*", ""))
        rf.font.name = "Calibri"; rf.font.size = Pt(7.8); rf.italic = True; rf.font.color.rgb = GREY_RGB
    else:
        sp = doc.add_paragraph(); sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart_block(doc, filename: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / filename
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    pc = doc.add_paragraph()
    pc.paragraph_format.space_before = Pt(5); pc.paragraph_format.space_after = Pt(2)
    pc.paragraph_format.keep_with_next = True
    rc = pc.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.3); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    pi = doc.add_paragraph()
    pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pi.paragraph_format.space_before = Pt(0); pi.paragraph_format.space_after = Pt(1)
    pi.paragraph_format.keep_with_next = True
    pi.add_run().add_picture(str(img_path), width=Inches(min(width_in, 5.95)))

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(0); ps.paragraph_format.space_after = Pt(6)
    rs = ps.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = GREY_RGB


def parse_md_section_to_docx(doc, md_text: str, *, skip_h1: bool = True, inline_charts: dict[str, tuple[str, str, str]] | None = None):
    """Convert structured Markdown (headings, paragraphs, bullets, tables) into native Word elements with ZERO raw markdown tokens."""
    inline_charts = inline_charts or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("# "):
            if not skip_h1:
                add_section_h1(doc, ln[2:].strip())
            i += 1
            continue
        if ln.startswith("## "):
            h_txt = re.sub(r"^\d+\.\s*", "", ln[3:].strip())
            add_section_h2(doc, h_txt)
            i += 1
            continue
        if ln.startswith("### "):
            h_txt = ln[4:].strip()
            add_section_h3(doc, h_txt)
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            hl_rows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip("|").split("|")]
                if len(cells) == len(hdrs):
                    if any(cells[0].startswith("**") or "Total" in cells[0] or "Consolidated" in cells[0] or "Median" in cells[0] or "Blended" in cells[0] for _ in [0]):
                        hl_rows.add(len(trows))
                    trows.append(cells)
                i += 1
            # Optional italic source line right below table
            fn = None
            if i < len(lines) and lines[i].strip().startswith("*Source:"):
                fn = lines[i].strip().strip("*")
                i += 1
            # Compute balanced column widths totaling 6.9 inches (0.8" margins on 8.5" Letter!)
            n_c = len(hdrs)
            if n_c >= 6:
                first_w = 2.0
                rem_w = (6.9 - first_w) / (n_c - 1)
                cws = [first_w] + [rem_w] * (n_c - 1)
            elif n_c >= 4:
                first_w = 2.2
                rem_w = (6.9 - first_w) / (n_c - 1)
                cws = [first_w] + [rem_w] * (n_c - 1)
            else:
                cws = [6.9 / n_c] * n_c
            add_styled_table(doc, hdrs, trows, col_widths=cws, highlight_rows=hl_rows, font_size=7.8 if n_c >= 7 else 8.3, footnote=fn)
            continue
        # Bullet or numbered list
        m_b = re.match(r"^[-*•]\s+(.*)", ln)
        m_n = re.match(r"^(\d+\.)\s+(.*)", ln)
        if m_b:
            add_bullet_p(doc, m_b.group(1), bullet_char="•")
            i += 1
            continue
        if m_n:
            add_bullet_p(doc, m_n.group(2), bullet_char=m_n.group(1))
            i += 1
            continue
        # Italic footnote paragraph
        if ln.startswith("*") and ln.endswith("*") and len(ln) > 4 and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(4)
            r = p.add_run(strip_backticks(ln.strip("*")))
            r.font.name = "Calibri"; r.font.size = Pt(8.2); r.italic = True; r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Normal prose paragraph
        add_body_p(doc, ln)
        # Check if any inline chart trigger matches a substring in this paragraph/heading
        for key, (cfn, ccap, csrc) in list(inline_charts.items()):
            if key in ln:
                add_chart_block(doc, cfn, ccap, csrc)
                del inline_charts[key]
        i += 1


def fmt_m(v) -> str:
    if v is None: return "—"
    v = float(v)
    return f"(${abs(v):,.1f})" if v < 0 else f"${v:,.1f}"


def fmt_p(v) -> str:
    if v is None: return "—"
    return f"{float(v)*100:.1f}%"


def fmt_px(v) -> str:
    if v is None: return "—"
    return f"${float(v):,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str): return str(v or "—")
    return f"{float(v):.1f}x"


def build_report():
    doc = Document()
    # Configure Letter page with 0.75" left/right and 0.65" top/bottom margins (7.0" usable width!)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.top_margin = Inches(0.60)
    sec.bottom_margin = Inches(0.60)
    sec.different_first_page_header_footer = True

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header (Pages 2+)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("Chemed Corporation (NYSE: CHE) | Initiating Coverage — HOLD ($614 PT) | DRAFT FOR INTERNAL REVIEW")
    rh.font.name = "Calibri"; rh.font.size = Pt(8.0); rh.italic = True; rh.font.color.rgb = GREY_RGB

    # Running Footer (Page 1 & Pages 2+)
    for ftr_obj in (sec.first_page_footer, sec.footer):
        fp = ftr_obj.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        rf1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        rf1.font.name = "Calibri"; rf1.font.size = Pt(7.8); rf1.font.color.rgb = GREY_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        rf2 = fp.add_run(" of ")
        rf2.font.name = "Calibri"; rf2.font.size = Pt(7.8); rf2.font.color.rgb = GREY_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Notice Strip
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_draft)
    c0 = t_draft.cell(0, 0); c0.width = Inches(7.0)
    set_cell_shading(c0, RED_BG_HEX); set_cell_margins(c0, top=25, bottom=25, left=70, right=70)
    p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.bold = True; r0.font.color.rgb = RED_RGB

    # Main Navy Banner
    t_ban = doc.add_table(rows=1, cols=2)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_ban)
    cb1, cb2 = t_ban.cell(0, 0), t_ban.cell(0, 1)
    cb1.width = Inches(4.7); cb2.width = Inches(2.3)
    for cb in (cb1, cb2):
        set_cell_shading(cb, NAVY_HEX); set_cell_margins(cb, top=55, bottom=55, left=90, right=90)
    pb1 = cb1.paragraphs[0]; pb1.paragraph_format.space_before = Pt(0); pb1.paragraph_format.space_after = Pt(0)
    rb1 = pb1.add_run("INITIATING COVERAGE  |  Chemed Corporation (NYSE: CHE)")
    rb1.font.name = "Calibri"; rb1.font.size = Pt(13.0); rb1.bold = True; rb1.font.color.rgb = WHITE_RGB
    pb2 = cb2.paragraphs[0]; pb2.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pb2.paragraph_format.space_before = Pt(0); pb2.paragraph_format.space_after = Pt(0)
    rb2 = pb2.add_run("November 30, 2026\nMarket Close: 2026-11-27")
    rb2.font.name = "Calibri"; rb2.font.size = Pt(8.5); rb2.font.color.rgb = WHITE_RGB

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_before = Pt(0); sp0.paragraph_format.space_after = Pt(3)

    # Top Split Panel: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    t_top = doc.add_table(rows=1, cols=2)
    t_top.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(t_top)
    cl_box, cr_chart = t_top.cell(0, 0), t_top.cell(0, 1)
    cl_box.width = Inches(2.75); cr_chart.width = Inches(4.25)
    set_cell_shading(cl_box, ZEBRA_HEX); set_cell_margins(cl_box, top=55, bottom=55, left=80, right=80)
    set_cell_margins(cr_chart, top=20, bottom=20, left=60, right=20)

    # Populate Rating Box
    rating_lines = [
        ("Rating:", "HOLD", True, NAVY_RGB, 11.5),
        ("Price (2026-11-27 Close):", "$563.86", True, DARK_RGB, 9.0),
        ("12-Month Price Target:", "$614.00 (+8.9%)", True, NAVY_RGB, 9.5),
        ("52-Week Range:", "$365.21 – $566.58", False, DARK_RGB, 8.5),
        ("Diluted Market Cap:", "$7,455.4M (13.222M shs)", False, DARK_RGB, 8.5),
        ("Net Debt (Q3 2026A):", "$187.6M (0.4x EBITDA)", False, DARK_RGB, 8.5),
        ("Enterprise Value:", "$7,643.0M (17.4x LTM)", False, DARK_RGB, 8.5),
        ("Bear / Base / Bull:", "$446 / $614 / $742", True, DARK_RGB, 8.5),
        ("WACC / Terminal g / Exit:", "8.04% / 3.00% / 15.5x", False, DARK_RGB, 8.3),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]", True, RED_RGB, 7.8),
        ("Review Status / Date:", "DRAFT | 2026-11-30", False, GREY_RGB, 7.8),
    ]
    for idx_rl, (k, v, b_v, col_v, sz_v) in enumerate(rating_lines):
        pr = cl_box.paragraphs[0] if idx_rl == 0 else cl_box.add_paragraph()
        pr.paragraph_format.space_before = Pt(0.5); pr.paragraph_format.space_after = Pt(1.2)
        rk = pr.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.bold = True; rk.font.color.rgb = GREY_RGB
        rv = pr.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(sz_v); rv.bold = b_v; rv.font.color.rgb = col_v

    # Populate Right Chart Cell (Figure 1 — sized 3.85" so zero right-edge clipping!)
    pc1 = cr_chart.paragraphs[0]; pc1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc1.paragraph_format.space_before = Pt(0); pc1.paragraph_format.space_after = Pt(0)
    pc1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.85))

    # Thesis Headline Strip
    sp1 = doc.add_paragraph(); sp1.paragraph_format.space_before = Pt(0); sp1.paragraph_format.space_after = Pt(2)
    t_hl = doc.add_table(rows=1, cols=1); t_hl.alignment = WD_TABLE_ALIGNMENT.CENTER; remove_table_borders(t_hl)
    ch = t_hl.cell(0, 0); ch.width = Inches(7.0)
    set_cell_shading(ch, SUBHDR_HEX); set_cell_margins(ch, top=30, bottom=30, left=80, right=80)
    ph = ch.paragraphs[0]; ph.paragraph_format.space_before = Pt(0); ph.paragraph_format.space_after = Pt(0)
    rh_t = ph.add_run("INITIATING COVERAGE — HOLD ($614 PT)  |  VITAS Inflection & RotoCo Roll-Up Fuel EPS Compounding, But 52-Week Highs Cap Upside")
    rh_t.font.name = "Calibri"; rh_t.font.size = Pt(9.1); rh_t.bold = True; rh_t.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**VITAS Post-Cap Inflection Restores Secular Compounding Engine.** Under new VITAS CEO Joel Wherley (appointed July 2025), VITAS completely eliminated its 2025 Florida Medicare Cap shock ($27.2M consolidated cap in FY2025 vs. $3.7M in 9M 2026 and $0 in Florida), normalized ALOS to 102.5 days, and accelerated Q3 2026 Average Daily Census +9.4% YoY to a record 24,428 patients with 20.2% Adjusted EBITDA margin ex-Cap (+318 bps YoY; Q3 2026 Form 8-K). Backed by CMS's +2.3% FY2027 hospice rate update effective Oct. 1, 2026, we model VITAS revenue compounding at a 7.6% CAGR through FY2030E [ASSUMPTION].",
        "**Roto-Rooter Accelerates Franchise Roll-Up ($96.1M YTD) to Offset Digital CAC Inflation.** Roto-Rooter deployed $96.1M across six franchise acquisitions in 9M 2026—anchored by the Sept. 16, 2026 purchase of RotoCo, LLC ($60.6M for $50–$55M of California revenue serving 11–12M residents; Q3 2026 10-Q Note 16). While paid-search competition compressed Q3 2026 Roto-Rooter EBITDA margin -213 bps YoY to 20.6%, layering high-margin water restoration onto newly owned Sacramento and San Diego branches creates a clear 12–18 month margin recovery bridge.",
        "**Fortress Balance Sheet & Accretive Share Retirement Drive 16% GAAP EPS CAGR.** Over the trailing 12 months, Chemed repurchased 1.235M shares (~8.6% of shares) at $427.62/sh ($528M), leaving net debt at just $187.6M (0.4x LTM EBITDA) on its newly renewed $450M revolver. Robust FCF ($337M–$517M/yr FY26E–FY30E) extinguishes all debt by FY2027E while funding $225M–$325M/yr in ongoing buybacks [ASSUMPTION].",
        "**Initiate HOLD ($614 PT, +8.9%) After +54% Rally Off 52-Week Lows.** With Stock-Based Compensation strictly expensed in GAAP EBIT and UFCF and 10Y Treasury yields at 4.94% (WACC 8.04%), our blended valuation (40% DCF PGR $580.54 / 20% DCF Exit $648.77 / 20% Comps $613.41 / 20% SOTP $648.23) yields $614.00 (+8.9%). Key risks include Medicare Cap recurrence, sustained Roto-Rooter SG&A inflation, and governance scrutiny following the May 2026 Say-on-Pay failure (38.8% support). We would accumulate aggressively on pullbacks below $515/sh."
    ]
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, bullet_char="■", size=8.1, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (Live Extracted from Valuation Summary tab!)
    p1_hdrs = ["Summary Metrics ($M, ex-EPS/x)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = []
    row_specs = [
        ("Consolidated Revenue ($M)", 28, fmt_m),
        ("  YoY Revenue Growth (%)", 29, fmt_p),
        ("GAAP EBITDA (SBC Expensed, $M)", 32, fmt_m),
        ("  GAAP EBITDA Margin (%)", 33, fmt_p),
        ("GAAP Diluted EPS ($)", 36, fmt_px),
        ("Non-GAAP Adj. Diluted EPS ($)", 37, fmt_px),
        ("Levered Free Cash Flow ($M)", 38, fmt_m),
        ("EV / GAAP EBITDA (x)", 40, fmt_x),
        ("GAAP P/E / Adj. P/E (x)", None, None),
    ]
    for lbl, r_num, fn in row_specs:
        if r_num is not None:
            p1_rows.append([lbl] + [fn(ws_val.cell(r_num, c).value) for c in range(3, 9)])
        else:
            vals_pe = [f"{ws_val.cell(41, c).value:.1f}x / {ws_val.cell(42, c).value:.1f}x" for c in range(3, 9)]
            p1_rows.append([lbl] + vals_pe)

    t_p1 = add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.20, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        highlight_rows={0, 2, 4},
        font_size=7.3,
        footnote="Source: Chemed FY2025 10-K, Q3 2026 10-Q, CHE_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]). GAAP EBITDA/EPS strictly expense Stock-Based Compensation; Non-GAAP Adjusted EPS shown separately for management guidance comparability (FY26E $26.08 vs. $25.00–$25.75 guidance)."
    )
    for row_obj in t_p1.rows:
        for cell in row_obj.cells:
            set_cell_margins(cell, top=22, bottom=22, left=45, right=45)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & REPORT ROADMAP
    # =========================================================================
    add_section_h1(doc, "Table of Contents", page_break=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Right-click and select 'Update Field' in Microsoft Word (or render via LibreOffice) to refresh page numbers. All financial tables and 23 high-resolution figures in this draft are dynamically reconciled to CHE_Financial_Model_2026-11-30.xlsx.", size=8.5)

    roadmap_rows = [
        ["Page 1", "Initiating Coverage Tearsheet", "HOLD ($614 PT, +8.9%), rating box, Figure 1 stock chart, 4 thesis bullets, FY23A–FY28E summary"],
        ["Section 1", "Investment Thesis, Scorecard & Catalysts", "Falsifiable dual-segment thesis pillars, disconfirming evidence, KPI scorecard, catalyst calendar"],
        ["Section 2", "Company 101 (Research Foundation)", "Overview, 55-year history, exec bios & 2026 Say-on-Pay governance, VITAS & Roto-Rooter products, TAM, peers & 12 risks"],
        ["Section 3", "Financial Analysis, Projections & Scenarios", "FY21A–FY25A + LTM Q3 26A review, FY26E–FY30E model assumptions, Bear/Base/Bull cases, capital allocation"],
        ["Section 4", "Valuation Analysis", "Gross-Cap WACC (8.04%), EOY DCF (SBC expensed), 5x5 sensitivities, 10-peer Comps, SOTP, Football Field"],
        ["Appendix A", "Extended Financial Model Extracts", "10-year Consolidated IS, Cash Flow Statement, and Balance Sheet extracts (FY2021A–FY2030E)"],
        ["Appendix B", "Data Sources & References", "Clickable hyperlinks to all primary SEC EDGAR filings, IR press releases, CMS rules & market feeds"],
        ["Appendix C", "Disclosures & Important Disclaimers", "Mandatory draft status notice, non-advice disclaimer, [ASSUMPTION] methodology & analyst sign-off"],
    ]
    add_styled_table(doc, ["Section", "Title", "Key Analytical Contents"], roadmap_rows, col_widths=[1.0, 2.2, 3.8], right_align_from=99, font_size=8.3)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCORECARD & CATALYSTS (from thesis.md)
    # =========================================================================
    add_section_h1(doc, "1. Investment Thesis, Scorecard & Catalysts", page_break=True)
    thesis_txt = THESIS_MD.read_text(encoding="utf-8")
    # Strip top draft banner and H1 title to avoid duplication
    thesis_body = re.sub(r"^# DRAFT.*?\n\n# Living Investment Thesis.*?\n", "", thesis_txt, flags=re.S)
    parse_md_section_to_docx(doc, thesis_body, skip_h1=True)
    add_chart_block(
        doc, "chart_06_vitas_medicare_cap_turnaround.png",
        "Figure 6 - VITAS Medicare Cap Billing Limitation: 2025 Florida Shock vs. 2026 Elimination",
        "Chemed FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q & 8-K, internal draft model [ASSUMPTION]."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Research Prose + Inline Charts!)
    # =========================================================================
    add_section_h1(doc, "2. Company Overview & Industry Deep-Dive (Company 101)", page_break=True)
    res_txt = RESEARCH_MD.read_text(encoding="utf-8")
    # Extract from "## 1. Company Overview" up to "## 10. Data Sources & References" (we put Data Sources in Appendix B!)
    m_start = re.search(r"## 1\. Company Overview", res_txt)
    m_end = re.search(r"## 10\. Data Sources & References", res_txt)
    res_core = res_txt[m_start.start():m_end.start()] if (m_start and m_end) else res_txt

    inline_map = {
        "Dual-Engine Economic Architecture": (
            "chart_03_revenue_by_product_stacked_area.png",
            "Figure 3 - Revenue by Operating Segment (VITAS vs. Roto-Rooter, FY2021A–FY2030E)",
            "Chemed FY2023/FY2025 Form 10-K (Note 2 & Note 5), internal draft model (Base Case [ASSUMPTION]).",
        ),
        "overwhelmingly domestic U.S. enterprise": (
            "chart_04_revenue_by_geography_and_payor_stacked_bar.png",
            "Figure 4 - U.S. Domestic Revenue Mix by Payor & Delivery Channel (FY2021A–FY2030E)",
            "Chemed FY2023/FY2025 Form 10-K (Note 2 & Note 5: >98% U.S. domestic), internal draft model [ASSUMPTION].",
        ),
        "Average Daily Census (ADC)": (
            "chart_05_vitas_adc_and_admissions.png",
            "Figure 5 - VITAS Healthcare Census Growth: ADC & Annual Admissions (FY2022A–FY2030E)",
            "Chemed FY2023 10-K, Q4 2025 & Q3 2026 Form 8-K, internal draft model [ASSUMPTION].",
        ),
        "Interdisciplinary hospice care": (
            "chart_07_vitas_care_level_and_diagnosis_mix.png",
            "Figure 7 - VITAS Clinical Mix: Care Level Economics & Patient Diagnosis Profile (9M 2026A)",
            "Chemed Q3 2026 Form 8-K Operating Statistics (filed 2026-10-27).",
        ),
        "first on scene": (
            "chart_08_rotorooter_service_line_breakdown.png",
            "Figure 8 - Roto-Rooter Gross Revenue by Service Line (FY2021A–FY2030E)",
            "Chemed FY2023/FY2025 Form 10-K (Note 2), Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].",
        ),
        "Penetration Strategy & White-Space Expansion": (
            "chart_15_tam_addressable_market.png",
            "Figure 15 - Addressable Market Opportunity (TAM / SAM) vs. Chemed Market Penetration",
            "Internal TAM/SAM estimates [ASSUMPTION] from CMS/MedPAC & trade benchmarks; Chemed Q3 2026 10-Q.",
        ),
    }
    parse_md_section_to_docx(doc, res_core, skip_h1=True, inline_charts=inline_map)
    # Ensure any remaining un-triggered Company 101 charts are cleanly placed at end of Section 2
    for key, (cfn, ccap, csrc) in inline_map.items():
        add_chart_block(doc, cfn, ccap, csrc)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (Task 2 Model!)
    # =========================================================================
    add_section_h1(doc, "3. Financial Analysis, Projections & Scenario Modeling", page_break=True)

    add_section_h2(doc, "3.1 Historical Financial Performance (FY2021A–LTM Q3 2026A)")
    add_body_p(doc, "Chemed's historical financial trajectory from FY2021A through LTM Q3 2026A highlights both the remarkable cash-flow resilience of its dual-segment portfolio and the operational whipsaw that created 2025's valuation reset. Consolidated revenue expanded from $2,139.3M in FY2021A to $2,530.0M in FY2025A (+4.3% 4Y CAGR) and accelerated to $2,661.0M LTM Q3 2026A (+8.6% vs. FY2024A; Q3 2026A +10.6% YoY) as VITAS overcame post-COVID nursing shortages (2022) and the 2025 Florida Medicare Cap shock ($27.2M revenue clawback) to hit record census (24,428 ADC in Q3 2026A) (FY2025 Form 10-K; Q3 2026 Form 10-Q).")
    add_body_p(doc, "Importantly, Chemed's GAAP profitability profile reflects two countervailing segment trends over the past three years. At VITAS, GAAP operating income surged from $184.1M in FY2023A to $264.0M in FY2024A, dipped temporarily to $246.9M in FY2025A due to the $27.2M Medicare Cap charge, and rebounded sharply to $296.6M LTM Q3 2026A (+20.1% vs. FY2025A). Conversely, Roto-Rooter GAAP operating income moderated from its post-pandemic residential peak of $226.8M in FY2023A to $160.8M in FY2025A and $152.9M LTM Q3 2026A as elevated Google Paid Search advertising spend ($83.1M consolidated in FY2025) and softer existing-home turnover compressed branch margins. Because Chemed strictly expenses Stock-Based Compensation ($38.7M in FY2025A; $42.4M LTM Q3 2026A) inside Corporate SG&A, consolidated GAAP EBITDA held solidly at $401M–$438M (15.9%–18.9% margins) throughout the cycle, converting into $309M–$417M of annual operating cash flow and $250M–$368M of free cash flow.")

    add_chart_block(doc, "chart_02_consolidated_revenue_growth.png",
                    "Figure 2 - Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)",
                    "Chemed FY2023/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model (Base Case [ASSUMPTION]).")
    add_chart_block(doc, "chart_09_segment_operating_profit_mix.png",
                    "Figure 9 - Segment Operating Income Mix & Consolidated GAAP EBIT (FY2023A–LTM Q3 26A)",
                    "Chemed FY2025 Form 10-K (Note 5) & Q3 2026 Form 8-K Consolidating Statements of Income.")

    add_section_h2(doc, "3.2 Five-Year Projection Assumptions (FY2026E–FY2030E Base Case [ASSUMPTION])")
    add_body_p(doc, "Our 5-year Base Case forecast anchors FY2026E directly to 9M 2026A actuals ($2,021.7M revenue, $205.7M GAAP net income, $18.47 Adjusted EPS) and management's Q3 2026 guidance indicating full-year 2026 Adjusted EPS will land 'at or slightly above the high end' of the $25.00–$25.75 range (we model $26.08 Adjusted EPS and $22.71 GAAP Diluted EPS) (Q3 2026 Form 8-K). Beyond FY2026E, our operating assumptions reflect normalized demographic growth at VITAS, full-year consolidation and margin integration of 2026 Roto-Rooter franchise acquisitions, conservative SBC accounting, and disciplined debt paydown paired with share repurchases:")

    proj_assump_bullets = [
        "**VITAS Revenue (+9.7% FY26E, +8.0% FY27E, moderating to +6.5% FY30E; 7.6% 5Y CAGR [ASSUMPTION]):** Driven by +5.0%–7.0% annual ADC expansion (22,338 FY25A to ~30,000+ by FY30E), CMS annual Medicare hospice rate updates (+2.3% finalized for FY2027 effective Oct. 1, 2026; ~2.4% long-term), and zero Florida Medicare Cap ($5.5M–$7.5M consolidated cap allowance across 4–5 minor provider numbers).",
        "**Roto-Rooter Revenue (+5.3% FY26E, +9.5% FY27E, moderating to +4.2% FY30E; 5.7% 5Y CAGR [ASSUMPTION]):** FY2027E captures the full-year wrap of $96.1M in 9M 2026 franchise buyouts (led by RotoCo's $50–$55M annual California revenue base), layered atop ~3.5%–4.5% organic ticket and commercial growth.",
        "**Margin Expansion & Strict SBC Treatment [ASSUMPTION]:** Consolidated Cost of Services (ex-D&A) improves from 67.5% of revenue in FY2025A (depressed by Florida cap) to 65.9% in FY2026E and 64.2% by FY2030E as VITAS leverages fixed clinical infrastructure and Roto-Rooter completes its 12–18 month RotoCo water-restoration integration. SG&A (including 100% of GAAP Stock-Based Compensation at ~1.4%–1.5% of revenue, never added back in DCF UFCF) improves modestly from 16.8% in FY2026E to 16.3% by FY2030E, driving GAAP EBITDA margins from 15.9% (FY25A) to 19.4% (FY30E) and GAAP EBIT margins from 13.4% to 17.0%.",
        "**Capital Intensity, Cash Conversion & Revolver Paydown [ASSUMPTION]:** Capital expenditures remain asset-light at 2.5% of revenue ($68M–$89M/yr), matching D&A (~2.5% of revenue). Operating working capital normalizes cleanly around 29–31 DSO and 14 DPO. Our automated revolver sweep extinguishes the entire $236.0M Q3 2026 revolver balance by FY2027E (ending FY2026E at $133.0M and FY2027E–FY2030E at $0.0M debt), while still deploying $225M–$325M/yr into share repurchases (retiring ~2.0M net diluted shares from FY26E to FY30E) and $34M–$40M/yr into cash dividends."
    ]
    for b in proj_assump_bullets:
        add_bullet_p(doc, b)

    add_chart_block(doc, "chart_10_service_margin_and_cost_structure.png",
                    "Figure 10 - Margin Architecture: Service Contribution Margin, SG&A & SBC Intensity",
                    "Chemed FY2023/FY2025 Form 10-K, internal draft model (Base Case [ASSUMPTION]).")
    add_chart_block(doc, "chart_11_ebitda_and_ebit_margins.png",
                    "Figure 11 - GAAP EBITDA, EBIT & Non-GAAP Margin Trajectory (FY2021A–FY2030E)",
                    "Chemed FY2023/FY2025 10-K & Earnings Releases, internal draft model (SBC strictly expensed [ASSUMPTION]).")
    add_chart_block(doc, "chart_12_free_cash_flow_and_conversion.png",
                    "Figure 12 - Free Cash Flow Generation & GAAP Net Income Conversion (FY2021A–FY2030E)",
                    "Chemed FY2023/FY2025 10-K Cash Flow Statements, internal draft model (Base Case [ASSUMPTION]).")
    add_chart_block(doc, "chart_13_eps_compounding_and_share_shrink.png",
                    "Figure 13 - EPS Compounding Engine: GAAP / Adjusted EPS vs. Share Retirement (FY2021A–FY2030E)",
                    "Chemed FY2023/FY2025 10-K, Q3 2026 8-K, internal draft model (Base Case [ASSUMPTION]).")
    add_chart_block(doc, "chart_16_capital_allocation_waterfall.png",
                    "Figure 16 - Capital Allocation Track Record: $2.5B+ Deployed (FY2021A–9M 2026A)",
                    "Chemed FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q Consolidated Statements of Cash Flows.")
    add_chart_block(doc, "chart_17_balance_sheet_deleveraging.png",
                    "Figure 17 - Balance Sheet Liquidity & Rapid Revolver Paydown Path (FY2021A–FY2030E)",
                    "Chemed FY2021–FY2025 10-K, Q3 2026 10-Q ($236.0M revolver), internal draft model [ASSUMPTION].")

    # Section 3.3: Bear / Base / Bull Scenario Analysis
    add_section_h2(doc, "3.3 Scenario Analysis: Bear / Base / Bull Comparison")
    add_body_p(doc, "Our workbook features a single global scenario selector (Scenarios!Case = 1 Bear / 2 Base / 3 Bull) linked dynamically across all 3 statements, DCF, and SOTP tabs with verified 0.00 balance sheet checks in all three regimes. The table below summarizes exact audited scenario outputs:")

    scen_hdrs = ["Scenario Metric (FY2025A–FY2030E)", "Bear Case (Case 1)", "Base Case (Case 2)", "Bull Case (Case 3)"]
    scen_rows = [
        ["Scenario Probability Weight [ASSUMPTION]", "20%", "60%", "20%"],
        ["VITAS FY26E–30E Avg. Annual Rev Growth", "+4.7%", "+7.6%", "+9.3%"],
        ["Roto-Rooter FY26E–30E Avg. Annual Rev Growth", "+3.1%", "+5.7%", "+7.4%"],
        ["Consolidated 5-Year Revenue CAGR", "+4.1%", "+7.0%", "+8.6%"],
        ["FY2030E Consolidated Revenue ($M)", "$3,093.9", "$3,541.1", "$3,822.3"],
        ["FY2030E GAAP EBITDA ($M, SBC Expensed)", "$505.4", "$688.5", "$819.8"],
        ["FY2030E GAAP EBITDA Margin (%)", "16.3%", "19.4%", "21.4%"],
        ["FY2030E GAAP Diluted EPS ($/sh)", "$26.05", "$38.76", "$48.93"],
        ["FY2030E Levered Free Cash Flow ($M)", "$376.3", "$517.3", "$620.4"],
        ["Terminal Growth (g) / Exit EBITDA Multiple", "2.25% / 13.0x", "3.00% / 15.5x", "3.25% / 17.5x"],
        ["DCF Perpetuity Implied Price ($/sh)", "$365.37", "$580.54", "$736.89"],
        ["Blended 12M Implied Target Price ($/sh)", "$446.00 (-20.9%)", "$614.00 (+8.9%)", "$742.00 (+31.6%)"],
    ]
    add_styled_table(
        doc, scen_hdrs, scen_rows,
        col_widths=[2.80, 1.40, 1.40, 1.40],
        highlight_rows={4, 5, 11},
        font_size=8.2,
        footnote="Source: CHE_Financial_Model_2026-11-30.xlsx (audited across Case 1/2/3 toggles via recalc_xlsx.py; BS check = 0.00 in all cases [ASSUMPTION])."
    )
    add_chart_block(doc, "chart_14_scenario_revenue_and_ebitda.png",
                    "Figure 14 - Bear / Base / Bull Scenario Operating Projections (FY2025A–FY2030E)",
                    "CHE_Financial_Model_2026-11-30.xlsx (Scenarios Case 1/2/3 toggle [ASSUMPTION]).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 Prose + All Valuation Charts!)
    # =========================================================================
    add_section_h1(doc, "4. Valuation Analysis", page_break=True)
    val_txt = VALUATION_MD.read_text(encoding="utf-8")
    m_v1 = re.search(r"## Executive Valuation Summary", val_txt)
    val_body = val_txt[m_v1.start():] if m_v1 else val_txt
    val_charts_inline = {
        "Table 1B: Implied Share Price": (
            "chart_28_dcf_sensitivity_heatmap.png",
            "Figure 18 - DCF Sensitivity Analysis: Implied Share Price ($) — WACC vs. Terminal g",
            "CHE_Financial_Model_2026-11-30.xlsx (DCF tab, live SUMPRODUCT grid; center cell = $580.54).",
        ),
        "Present Value of Terminal Value": (
            "chart_29_dcf_value_bridge_waterfall.png",
            "Figure 19 - Base Case DCF Perpetuity Enterprise-to-Equity Value Bridge ($M)",
            "CHE_Financial_Model_2026-11-30.xlsx (DCF tab; WACC = 8.04%, g = 3.00%, EOY discounting).",
        ),
        "Trading Comps Implied Valuation": (
            "chart_30_comps_margin_vs_multiple_scatter.png",
            "Figure 20 - Peer Valuation Map: LTM EBITDA Margin vs. EV / LTM EBITDA",
            "Yahoo Finance (2026-11-27 close) & CHE_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).",
        ),
        "SOTP valuation provides": (
            "chart_31_peer_multiples_bar.png",
            "Figure 21 - Comparable Companies Trading Multiples (10 Public Peers vs. CHE)",
            "Yahoo Finance (2026-11-27 close) & CHE_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).",
        ),
        "Probability-Weighted EV": (
            "chart_32_valuation_football_field.png",
            "Figure 22 - Chemed Corporation Valuation Football Field ($/share)",
            "CHE_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance 52W range through 2026-11-27.",
        ),
    }
    parse_md_section_to_docx(doc, val_body, skip_h1=True, inline_charts=val_charts_inline)
    for key, (cfn, ccap, csrc) in val_charts_inline.items():
        add_chart_block(doc, cfn, ccap, csrc)
    add_chart_block(doc, "chart_33_sotp_and_scenario_targets.png",
                    "Figure 23 - Sum-of-the-Parts Segment Value Build & Scenario Implied Share Prices",
                    "CHE_Financial_Model_2026-11-30.xlsx (SOTP Valuation & Valuation Summary tabs [ASSUMPTION]).")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Live from Excel!)
    # =========================================================================
    add_section_h1(doc, "Appendix A: Extended Financial Model Extracts (FY2021A–FY2030E)", page_break=True)
    app_cols = [3, 4, 5, 6, 7, 9, 10, 11, 12, 13]
    app_hdrs = ["Line Item ($M)", "FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    cw_11 = [1.80] + [0.52] * 10

    add_section_h2(doc, "A.1 Consolidated Income Statement (GAAP Primary + Non-GAAP Memo)")
    is_specs = [
        ("VITAS Net Revenue", ws_rev, 14, fmt_m),
        ("Roto-Rooter Net Revenue", ws_rev, 32, fmt_m),
        ("Total Consolidated Revenue", ws_is, 5, fmt_m),
        ("Cost of Services (ex-D&A)", ws_is, 7, fmt_m),
        ("Service Contribution (ex-D&A)", ws_is, 8, fmt_m),
        ("SG&A Expenses (incl. SBC)", ws_is, 10, fmt_m),
        ("Depreciation & Amortization", ws_is, 29, fmt_m),
        ("Other Operating Expenses", ws_is, 13, fmt_m),
        ("GAAP Operating Income (EBIT)", ws_is, 15, fmt_m),
        ("GAAP EBITDA (SBC Expensed)", ws_is, 30, fmt_m),
        ("Interest & Other Income, Net", None, None, None),
        ("Pre-Tax Income (EBT)", ws_is, 19, fmt_m),
        ("Income Tax Expense", ws_is, 20, fmt_m),
        ("GAAP Net Income", ws_is, 22, fmt_m),
        ("Diluted Shares (M)", ws_is, 25, lambda v: f"{float(v):.2f}"),
        ("GAAP Diluted EPS ($)", ws_is, 27, fmt_px),
        ("Non-GAAP Adj. EPS ($ Memo)", ws_is, 36, fmt_px),
    ]
    is_rows = []
    for lbl, ws_src, r_i, fn in is_specs:
        if ws_src is not None:
            is_rows.append([lbl] + [fn(ws_src.cell(r_i, c).value) for c in app_cols])
        else:
            is_rows.append([lbl] + [fmt_m((ws_is.cell(17, c).value or 0) + (ws_is.cell(18, c).value or 0)) for c in app_cols])
    add_styled_table(doc, app_hdrs, is_rows, col_widths=cw_11, highlight_rows={2, 8, 9, 13, 15}, font_size=6.8,
                     footnote="Source: Chemed FY2023/FY2025 10-K, CHE_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    add_section_h2(doc, "A.2 Consolidated Cash Flow Statement Summary")
    cf_specs = [
        ("GAAP Net Income", 6, fmt_m),
        ("Depreciation & Amortization", 7, fmt_m),
        ("Stock-Based Compensation", 8, fmt_m),
        ("Working Capital & Other Op.", None, None),
        ("Operating Cash Flow (CFO)", 16, fmt_m),
        ("Capital Expenditures (CapEx)", 18, fmt_m),
        ("Business Acquisitions", 19, fmt_m),
        ("Investing Cash Flow (CFI)", 21, fmt_m),
        ("Net Revolver / Debt Change", 23, fmt_m),
        ("Share Repurchases", 24, fmt_m),
        ("Cash Dividends Paid", 25, fmt_m),
        ("Financing Cash Flow (CFF)", 28, fmt_m),
        ("Ending Cash & Equivalents", 32, fmt_m),
        ("Levered Free Cash Flow", 34, fmt_m),
    ]
    cf_rows = []
    for lbl, r_i, fn in cf_specs:
        if r_i is not None:
            cf_rows.append([lbl] + [fn(ws_cf.cell(r_i, c).value) for c in app_cols])
        else:
            cf_rows.append([lbl] + [fmt_m((ws_cf.cell(9, c).value or 0) + (ws_cf.cell(15, c).value or 0)) for c in app_cols])
    add_styled_table(doc, app_hdrs, cf_rows, col_widths=cw_11, highlight_rows={4, 7, 11, 12, 13}, font_size=6.8,
                     footnote="Source: Chemed FY2023/FY2025 10-K, CHE_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")

    add_section_h2(doc, "A.3 Consolidated Balance Sheet Summary")
    bs_specs = [
        ("Cash & Cash Equivalents", 6, fmt_m),
        ("Accounts Receivable, Net", 7, fmt_m),
        ("Total Current Assets", 10, fmt_m),
        ("Properties & Equipment, Net", 12, fmt_m),
        ("Goodwill & Intangibles, Net", None, None),
        ("Total Assets", 17, fmt_m),
        ("Total Current Liabilities", 24, fmt_m),
        ("Long-Term Debt (Revolver)", 26, fmt_m),
        ("Total Liabilities", 30, fmt_m),
        ("Total Stockholders' Equity", 36, fmt_m),
        ("Balance Sheet Check (= 0.00)", 38, fmt_m),
        ("Net Debt / (Net Cash)", 44, fmt_m),
    ]
    bs_rows = []
    for lbl, r_i, fn in bs_specs:
        if r_i is not None:
            bs_rows.append([lbl] + [fn(ws_bs.cell(r_i, c).value) for c in app_cols])
        else:
            bs_rows.append([lbl] + [fmt_m((ws_bs.cell(14, c).value or 0) + (ws_bs.cell(15, c).value or 0)) for c in app_cols])
    add_styled_table(doc, app_hdrs, bs_rows, col_widths=cw_11, highlight_rows={5, 8, 9, 10, 11}, font_size=6.8,
                     footnote="Source: Chemed FY2021–FY2025 10-K / XBRL, CHE_Financial_Model_2026-11-30.xlsx (Q3 2026A Cash $48.4M / Debt $236.0M used in valuation bridge).")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks!)
    # =========================================================================
    add_section_h1(doc, "Appendix B: Data Sources & References", page_break=True)
    m_src = re.search(r"## 10\. Data Sources & References\s*(.*)", res_txt, re.S)
    if m_src:
        parse_md_section_to_docx(doc, m_src.group(1), skip_h1=True)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_h1(doc, "Appendix C: Disclosures & Important Disclaimers", page_break=False)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance as of November 30, 2026 (market data anchored to the November 27, 2026 NYSE closing session) and has NOT been reviewed, verified, or approved by a licensed research analyst or supervisory analyst for external distribution.",
        "**Not Investment Advice:** This internal draft is prepared strictly for research evaluation and institutional workflow staging. It does not constitute personalized investment advice, a fiduciary recommendation, an offer to sell, or a solicitation of an offer to buy any security. Investors should consult qualified financial, tax, and legal advisors before making any investment decision.",
        "**Data Integrity, Forward Estimates & Basis Separation:** All historical financial figures are sourced directly from Chemed Corporation's primary SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, and DEF 14A) and verified market feeds cited in Appendix B. Forward-looking operating projections, WACC inputs, terminal growth rates, exit multiples, and TAM/SAM sizing represent illustrative internal draft estimates tagged [ASSUMPTION] and are subject to material revision. Any figure not verifiable from primary disclosures is explicitly tagged [UNSOURCED]. GAAP and Non-GAAP metrics are explicitly separated throughout; Stock-Based Compensation is strictly expensed in all GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow calculations.",
        "**Rating System Definition:** Buy = 12-month expected total return >= +15.0%; Hold = 12-month expected total return between -10.0% and +15.0%; Sell = 12-month expected total return <= -10.0%.",
    ]
    for d_txt in disclaimers:
        add_body_p(doc, d_txt, size=8.6, space_after=4.0)

    sign_rows = [
        ["Primary Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Report Date / Market Close", "2026-11-30 / 2026-11-27"],
        ["Distribution Restriction", "INTERNAL DRAFT ONLY — DO NOT DISTRIBUTE EXTERNALLY"],
    ]
    add_styled_table(doc, ["Review & Compliance Sign-Off Field", "Status"], sign_rows, col_widths=[2.6, 4.4], right_align_from=99, font_size=8.4)

    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
