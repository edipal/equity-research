#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional DOCX Assembly Script
The Cooper Companies, Inc. (NASDAQ: COO) — Initiating Coverage Report
Report Date: 2026-11-30 | Market Close: 2026-11-27

Reads:
  - research/companies/COO/models/COO_Financial_Model_2026-11-30.xlsx (data_only=True, LibreOffice-cached)
  - research/companies/COO/reports/COO_Research_Document_2026-11-30.md
  - research/companies/COO/reports/COO_Valuation_Analysis_2026-11-30.md
  - research/companies/COO/reports/charts/*.png (22 institutional 300-DPI PNGs)

Writes:
  - research/companies/COO/reports/COO_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

BASE_DIR = Path("research/companies/COO")
MODEL_PATH = BASE_DIR / "models/COO_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BASE_DIR / "reports/COO_Research_Document_2026-11-30.md"
VALUATION_MD = BASE_DIR / "reports/COO_Valuation_Analysis_2026-11-30.md"
CHART_DIR = BASE_DIR / "reports/charts"
OUT_DOCX = BASE_DIR / "reports/COO_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
WARN_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)


def set_cell_shading(cell, fill_hex: str) -> None:
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC") -> None:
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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hl.append(new_run)
    paragraph._p.append(hl)


def add_field(run, instr_text: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instr_text} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


# Clean inline markdown token parser -> native Calibri runs & clickable hyperlinks (ZERO raw ** or ` or # left!)
INLINE_TOKEN_RE = re.compile(
    r'(\[[^\]]+\]\(https?://[^\)]+\)'
    r'|\*\*[^*]+\*\*'
    r'|\*[^*]+\*'
    r'|`[^`]+`)'
)


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB, base_bold: bool = False) -> None:
    # Strip any leftover local markdown links and all inline backticks first so nested **...`...`** never leaks raw tokens
    text = re.sub(r'\[([^\]]+)\]\((?!https?://)[^\)]+\)', r'\1', text)
    text = text.replace("`", "")
    parts = INLINE_TOKEN_RE.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("[") and "](" in part and part.endswith(")"):
            m = re.match(r'^\[([^\]]+)\]\((https?://[^\)]+)\)$', part)
            if m:
                add_hyperlink(p, m.group(1), m.group(2), font_size=base_size)
                continue
        elif part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2].replace("**", ""))
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            continue
        elif part.startswith("*") and part.endswith("*"):
            r = p.add_run(part[1:-1].replace("*", ""))
            r.italic = True
            r.bold = base_bold
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            continue
        r = p.add_run(part.replace("**", ""))
        r.bold = base_bold
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_sec_heading(doc: Document, title: str, level: int = 1) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    if level == 1:
        p.style = doc.styles["Heading 1"]
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(13.5); r.bold = True; r.font.color.rgb = NAVY_RGB
    elif level == 2:
        p.style = doc.styles["Heading 2"]
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(11.0); r.bold = True; r.font.color.rgb = NAVY_RGB
    else:
        p.style = doc.styles["Heading 3"]
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(title)
        r.font.name = "Calibri"; r.font.size = Pt(10.0); r.bold = True; r.font.color.rgb = DARK_RGB


def add_body_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size)


def add_bullet_para(doc: Document, text: str, bullet_char: str = "• ", space_after: float = 3.0, size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.font.name = "Calibri"; rb.font.size = Pt(size); rb.bold = True; rb.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_chart(doc: Document, img_name: str, caption: str, source: str, width_in: float = 5.85) -> None:
    img_path = CHART_DIR / img_name
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    rs = src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = GREY_RGB


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     bold_rows: set[int] | None = None,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.0,
                     caption: str | None = None,
                     source: str | None = None) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        rc = cp.add_run(caption)
        rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_tr = tbl.rows[0]._tr
    hdr_trPr = hdr_tr.get_or_add_trPr()
    hdr_trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        tr = tbl.rows[i + 1]._tr
        trPr = tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_b = (i in bold_rows) or is_hl
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        pad_v = 18 if font_size <= 7.2 else 32
        for j, val in enumerate(row_vals):
            cell = tbl.cell(i + 1, j)
            if bg != "FFFFFF":
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = DARK_RGB
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = GREY_RGB


def render_md_section(doc: Document, md_text: str, chart_hooks: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Parse markdown section lines cleanly into native Word headings, paragraphs, bullets, and tables."""
    chart_hooks = chart_hooks or {}
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < len(lines) and re.match(r'^\|[\s\-:|]+\|$', lines[i + 1].strip()):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            b_rows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any(c.startswith("**") for c in raw_cells):
                    b_rows.add(len(t_rows))
                t_rows.append([c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells])
                i += 1
            if t_rows:
                hl = {len(t_rows) - 1} if (len(t_rows) - 1) in b_rows else set()
                add_styled_table(doc, hdrs, t_rows, bold_rows=b_rows, highlight_rows=hl, font_size=7.8)
            continue
        # Headings
        if ln.startswith("## "):
            h_txt = ln[3:].strip()
            add_sec_heading(doc, h_txt, level=2)
            for key, (img, cap, src) in chart_hooks.items():
                if key.lower() in h_txt.lower():
                    add_chart(doc, img, cap, src)
            i += 1
            continue
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip(), level=3)
            i += 1
            continue
        if ln.startswith("#### "):
            add_sec_heading(doc, ln[5:].strip(), level=3)
            i += 1
            continue
        # Bullets / Numbered items
        if ln.startswith("- ") or ln.startswith("* "):
            add_bullet_para(doc, ln[2:].strip(), bullet_char="• ")
            i += 1
            continue
        m_num = re.match(r'^(\d+)\.\s+(.*)$', ln)
        if m_num:
            add_bullet_para(doc, m_num.group(2).strip(), bullet_char=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Italic footnote line
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(4)
            r = p.add_run(ln.strip("*").replace("`", "").replace("**", ""))
            r.font.name = "Calibri"; r.font.size = Pt(8.2); r.italic = True; r.font.color.rgb = GREY_RGB
            i += 1
            continue
        # Standard paragraph
        add_body_para(doc, ln)
        i += 1


def split_md_by_h2(md_path: Path) -> dict[str, str]:
    txt = md_path.read_text(encoding="utf-8")
    sections = {}
    cur = "PREAMBLE"
    buf = []
    for ln in txt.splitlines():
        if ln.startswith("## "):
            sections[cur] = "\n".join(buf)
            cur = ln[3:].strip()
            buf = []
        else:
            buf.append(ln)
    sections[cur] = "\n".join(buf)
    return sections


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_n(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:,.1f}" if v >= 0 else f"({abs(v):,.1f})"


def fmt_p(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v * 100:.1f}%"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.2f}"


def fmt_x(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.1f}x"


def build_docx() -> None:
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

    doc = Document()

    # Configure Letter page, tight institutional margins (0.65" L/R, 0.55" T/B -> 7.2" usable width)
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11.0)
    sec.left_margin = Inches(0.65)
    sec.right_margin = Inches(0.65)
    sec.top_margin = Inches(0.55)
    sec.bottom_margin = Inches(0.55)
    sec.different_first_page_header_footer = False

    # Base Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # Running Header & Footer (Draft Banner + Page X of Y)
    hdr_p = sec.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  The Cooper Companies, Inc. (NASDAQ: COO)  |  Nov 30, 2026")
    rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.italic = True; rh.font.color.rgb = GREY_RGB

    ftr_p = sec.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rf1 = ftr_p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.8); rf1.font.color.rgb = GREY_RGB
    r_pg = ftr_p.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
    add_field(r_pg, "PAGE")
    rf2 = ftr_p.add_run(" of ")
    rf2.font.name = "Calibri"; rf2.font.size = Pt(7.8); rf2.font.color.rgb = GREY_RGB
    r_np = ftr_p.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
    add_field(r_np, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Notice Bar
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.cell(0, 0)
    dc.width = Inches(7.2)
    set_cell_shading(dc, WARN_HEX)
    set_cell_margins(dc, top=30, bottom=30, left=60, right=60)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.bold = True; dr.font.color.rgb = RED_RGB

    # Title Banner
    ban_tbl = doc.add_table(rows=1, cols=2)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b0, b1 = ban_tbl.cell(0, 0), ban_tbl.cell(0, 1)
    b0.width = Inches(4.8); b1.width = Inches(2.4)
    set_cell_shading(b0, NAVY_HEX); set_cell_shading(b1, NAVY_HEX)
    set_cell_margins(b0, top=60, bottom=60, left=80, right=60)
    set_cell_margins(b1, top=60, bottom=60, left=60, right=80)
    bp0 = b0.paragraphs[0]; bp0.paragraph_format.space_before = Pt(0); bp0.paragraph_format.space_after = Pt(0)
    r_ic = bp0.add_run("INITIATING COVERAGE\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(9.0); r_ic.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = bp0.add_run("The Cooper Companies, Inc. (NASDAQ: COO)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(14.5); r_co.bold = True; r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    bp1 = b1.paragraphs[0]; bp1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    bp1.paragraph_format.space_before = Pt(0); bp1.paragraph_format.space_after = Pt(0)
    r_dt = bp1.add_run("Report Date: November 30, 2026\nMarket Close: November 27, 2026\nMedTech / Ophthalmic Goods")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.2); r_dt.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Top 2-Column Grid: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tl, tr = top_tbl.cell(0, 0), top_tbl.cell(0, 1)
    tl.width = Inches(3.05); tr.width = Inches(4.15)
    set_cell_margins(tl, top=50, bottom=30, left=20, right=60)
    set_cell_margins(tr, top=50, bottom=30, left=40, right=10)

    # Rating sub-table inside Left Cell
    p_rat = tl.paragraphs[0]
    p_rat.paragraph_format.space_before = Pt(0); p_rat.paragraph_format.space_after = Pt(3)
    rr1 = p_rat.add_run("RATING: BUY   |   12M TARGET: $83.00 (+33.3%)")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(9.5); rr1.bold = True; rr1.font.color.rgb = GREEN_RGB

    kv_lines = [
        ("Current Price (2026-11-27):", "$62.28"),
        ("12-Month Target Price:", "$83.00 (Unrounded: $82.63)"),
        ("Implied 12M Total Return:", "+33.3% (No Dividend)"),
        ("52-Week Trading Range:", "$51.01 – $89.83"),
        ("Diluted Shares (TSM):", "191.7M (190.1M Basic)"),
        ("Diluted Market Cap:", "$11.94B ($11,938M)"),
        ("Net Debt + NCI (excl. Leases):", "$2.39B ($2,390M)"),
        ("Enterprise Value:", "$14.33B ($14,328M)"),
        ("Bear / Base / Bull Range:", "$53.00 / $83.00 / $113.00"),
        ("WACC / Term. g / Exit Mult:", "8.30% / 2.75% / 13.0x"),
        ("Fiscal Year End:", "October 31 (Latest: Q3 FY26)"),
    ]
    for k, v in kv_lines:
        pk = tl.add_paragraph()
        pk.paragraph_format.space_before = Pt(0); pk.paragraph_format.space_after = Pt(1.5)
        rk = pk.add_run(k + " "); rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = pk.add_run(v); rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.color.rgb = DARK_RGB

    pa = tl.add_paragraph()
    pa.paragraph_format.space_before = Pt(4); pa.paragraph_format.space_after = Pt(0)
    ra = pa.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nReview Date: November 30, 2026  |  Status: DRAFT")
    ra.font.name = "Calibri"; ra.font.size = Pt(7.5); ra.italic = True; ra.font.color.rgb = GREY_RGB

    # Right Cell: Figure 1 Stock Price Chart
    ptr = tr.paragraphs[0]
    ptr.paragraph_format.space_before = Pt(0); ptr.paragraph_format.space_after = Pt(1)
    rtr = ptr.add_run("Figure 1 - COO 24-Month Share Price & Relative Performance")
    rtr.font.name = "Calibri"; rtr.font.size = Pt(8.0); rtr.bold = True; rtr.font.color.rgb = NAVY_RGB
    pimg = tr.add_paragraph()
    pimg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pimg.paragraph_format.space_before = Pt(0); pimg.paragraph_format.space_after = Pt(1)
    pimg.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))
    psrc = tr.add_paragraph()
    psrc.paragraph_format.space_before = Pt(0); psrc.paragraph_format.space_after = Pt(0)
    rsrc = psrc.add_run("Source: Yahoo Finance daily close through 2026-11-27; SEC 8-K filings.")
    rsrc.font.name = "Calibri"; rsrc.font.size = Pt(7.0); rsrc.italic = True; rsrc.font.color.rgb = GREY_RGB

    # Headline Thesis Bar
    th_tbl = doc.add_table(rows=1, cols=1)
    th_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    thc = th_tbl.cell(0, 0); thc.width = Inches(7.2)
    set_cell_shading(thc, SUBHDR_HEX)
    set_cell_margins(thc, top=24, bottom=24, left=65, right=65)
    thp = thc.paragraphs[0]; thp.paragraph_format.space_before = Pt(0); thp.paragraph_format.space_after = Pt(0)
    thr = thp.add_run("INITIATING COVERAGE — BUY ($83.00 PT, +33.3%) | CAPEX INFLECTION, $2.5B FCF SURGE & GOVERNANCE RESET AT 10.4x FY27E EBITDA")
    thr.font.name = "Calibri"; thr.font.size = Pt(8.5); thr.bold = True; thr.font.color.rgb = NAVY_RGB

    # 4 Quantified Page-1 Thesis Bullets (Compact so Page 1 fits cleanly on 1 page!)
    p1_bullets = [
        "**De-Rating Disconnect Prices CooperVision at ~12x with CooperSurgical Nearly Free.** Down -44.6% from its Sept 2024 peak ($112.38) after Q3–Q4 FY26 U.S. channel destocking, a settled $272.0M fertility litigation charge, and the Sept 2026 decision to retain CSI, COO trades at just 10.4x FY27E normalized GAAP EBITDA ($1,372.5M) and 13.6x FY27E Non-GAAP EPS ($4.57) vs. 14.0x MedTech median and 17.7x pure-play peer Alcon (ALC). Our SOTP cross-check ($87.71/sh) highlights a ~29% conglomerate discount.",
        "**MyDay CapEx Peak Triggers a Tripling of Free Cash Flow ($2.53B Cumulative FY26E–FY28E).** Consolidated CapEx peaked at $421.2M (10.8% of revenue) in FY24 and fell to 6.4% in Q3 FY26, driving record Q3 FCF of $273.0M (+66% YoY) and 9M FCF of $528.1M (+86% YoY). We project FCF expanding from $433.9M (FY25A) to $1,214.1M by FY30E [ASSUMPTION], funding $2.42B of accretive buybacks ($3.0B auth.) while deleveraging Net Debt/Non-GAAP EBITDA from 1.94x to net-cash by FY30E.",
        "**Transformative Governance Reset Under Walt Rosebrough & Shlomo Nachman.** Following activist campaigns by Browning West and JANA Partners, CEO Al White resigned Oct 27, 2026; ex-STERIS CEO Walt Rosebrough (10x TSR / 18% annualized 2007–2021) took operational control as Executive Chair alongside incoming director Shlomo Nachman (27-yr J&J Vision Group Chairman), a streamlined 7-member MedTech Board, and reaffirmed FY26 guidance ($4.229–$4.252B rev; $4.51–$4.55 Non-GAAP EPS).",
        "**Valuation & Key Risks.** Our $83.00 12M target blends 50% DCF Perpetuity ($79.95; WACC 8.30%, g 2.75%, EOY, SBC expensed), 25% DCF Exit ($86.42; 13.0x FY30E EBITDA), and 25% Comps ($84.19; 13.5x FY27E EBITDA), supported by our $81.20 probability-weighted scenario value (Bear $53 / Base $83 / Bull $113). Key risks: prolonged CVI destocking/APAC softness, Miudella non-hormonal IUD erosion of Paragard, and CEO search execution.",
    ]
    for btxt in p1_bullets:
        add_bullet_para(doc, btxt, bullet_char="■ ", space_after=1.5, size=7.7)

    # Page 1 Financial & Valuation Summary Table (FY24A, FY25A, LTM, FY26E, FY27E, FY28E)
    p1_cols = [5, 6, 7, 8, 9, 10]
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E"]
    ev_curr = float(ws_dcf["C19"].value)
    px_curr = float(ws_dcf["C8"].value)
    p1_rows = [
        ["Consolidated Revenue ($M)"] + [fmt_n(ws_is.cell(5, c).value) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_n(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_n(ws_is.cell(34, c).value) for c in p1_cols],
        ["Non-GAAP Operating Margin (%)"] + [fmt_p(ws_is.cell(43, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(28, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(50, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_n(ws_cf.cell(32, c).value) for c in p1_cols],
        ["EV / Revenue (x)"] + [fmt_x(ev_curr / float(ws_is.cell(5, c).value)) for c in p1_cols],
        ["EV / GAAP EBITDA (x)"] + [fmt_x(ev_curr / float(ws_is.cell(34, c).value)) for c in p1_cols],
        ["P / Non-GAAP Diluted EPS (x)"] + [fmt_x(px_curr / float(ws_is.cell(50, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.40, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        bold_rows={0, 4, 7, 8}, highlight_rows={8, 10}, font_size=7.0,
        source="COO FY2024/FY2025 Form 10-K, Q3 FY2026 Form 10-Q, internal draft model [ASSUMPTION]. 'A'=Actual; 'E'=Draft Estimate. SBC strictly expensed."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_para(doc, "Note: Update Word field codes if edited in Microsoft Word; LibreOffice PDF export refreshes page indices automatically.", size=8.2)

    toc_roadmap = [
        ["Section", "Coverage Scope", "Key Exhibits & Tables"],
        ["Page 1: Initiating Coverage", "Rating Box, Stock Chart, 4 Quantified Bullets, Summary Table", "Figure 1; Financial Summary"],
        ["1. Investment Thesis & Risks", "5 Quantified Thesis Pillars, Falsifiable Triggers, 12 Risks", "Figures 11, 13; Scorecard"],
        ["2. Company 101 & Industry", "Overview, History, Management Bios, Products, GTM, TAM, Peers", "Figures 5–8, 14–16; Segment & TAM Tables"],
        ["3. Financial Analysis & Scenarios", "FY22A–FY30E P&L/CF/BS, GAAP vs Non-GAAP, Bear/Base/Bull", "Figures 2–4, 9–12, 17–18; Full Statements"],
        ["4. Valuation Analysis", "WACC, EOY DCF, 5x5 Sensitivities, 9-Peer Comps, SOTP, Football Field", "Figures 19–22; Sensitivity & Comps Tables"],
        ["Appendices A, B & C", "Extended 9-Year Statements, Hyperlinked Sources & Disclaimers", "Complete Audit Trail & Sign-Off Block"],
    ]
    add_styled_table(doc, toc_roadmap[0], toc_roadmap[1:], col_widths=[1.8, 3.1, 2.3], font_size=8.3)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "1. INVESTMENT THESIS & RISK FRAMEWORK", level=1)
    add_body_para(
        doc,
        "We initiate coverage of The Cooper Companies, Inc. (NASDAQ: COO) with a **Buy** rating and a **12-month Price Target of $83.00** (+33.3% implied upside vs. the November 27, 2026 close of **$62.28**). CooperCompanies presents a classic MedTech dislocation: investors have aggressively punished the shares (-44.6% off the Sept 2024 high of $112.38) for a confluence of largely non-recurring or cyclical 2025–2026 headwinds — proactive U.S. contact lens distributor destocking, a now-settled $272.0 million fertility litigation accrual, apprehension over Sebela's Miudella copper IUD launch, and the Board's September 9, 2026 decision to retain CooperSurgical — while overlooking two powerful, quantifiable inflection points unfolding simultaneously: (1) a tripling of organic Free Cash Flow as multi-year MyDay manufacturing CapEx crests, and (2) an activist-catalyzed governance overhaul installing proven MedTech value creator **Walt Rosebrough** (former STERIS CEO, 10x TSR) as Executive Chair alongside former Johnson & Johnson Vision Group Chairman **Shlomo Nachman**."
    )

    thesis_pillars = [
        "**Pillar 1 — Crown-Jewel CooperVision Oligopoly Reaccelerates Post-Destocking (FY27E +6.1% Growth, >35% EBITDA Margin).** CooperVision commands ~25% global share in the ~$11.2B four-player soft contact lens oligopoly alongside J&J, Alcon, and Bausch + Lomb. Crucially, higher-margin **Toric & Multifocal** lenses compounded at +10.5% (FY22–FY25) and crossed **50.1% of CVI sales** in LTM Q3 FY26 ($1,424.6M). While proactive U.S. distributor inventory reductions stalled Q3–Q4 FY26 reported growth, management confirmed healthy mid-single-digit end-patient consumption, EMEA grew +12% in 9M FY26, and MiSight 1 day enters Japan following August 2025 MHLW approval.",
        "**Pillar 2 — MyDay CapEx Peak Drives a Historic Free Cash Flow Inflection ($2.53B Cumulative FY26E–FY28E).** Following $1.18B of heavy manufacturing CapEx during FY23–FY25 (peaking at 10.8% of revenue in FY24) to build out automated MyDay daily SiHy capacity, CapEx intensity dropped to 6.4% in Q3 FY26, propelling Q3 FCF up +66% YoY to a record **$273.0 million** and 9M FY26 FCF up +86% to **$528.1 million**. Even after absorbing the $263M net August 2026 fertility litigation cash payout, we project **$2,530.7 million** of cumulative FY26E–FY28E FCF (beating management's >$2.2B objective) and **$1,214.1 million** annual FCF by FY30E [ASSUMPTION].",
        "**Pillar 3 — Activist-Driven Governance Overhaul Unlocks Operational & Margin Discipline.** Following campaigns by Browning West (Dec 2025 Cooperation Agreement) and JANA Partners (Sept 2026 letter), the Board executed a sweeping reset on October 27, 2026: CEO Albert White resigned immediately, Walt Rosebrough assumed direct operational oversight as Executive Chair, Shlomo Nachman joined the Board (effective Dec 8, 2026), and three legacy directors opted not to stand for reelection, streamlining the Board to 7 MedTech-heavy directors. Combined with $50M in annualized OneCooper restructuring savings and waning EU MDR/integration costs, we forecast GAAP EBIT margin expanding from 16.7% (FY25A) to 26.0% by FY30E (Non-GAAP EBIT margin reaching 29.3%) [ASSUMPTION].",
        "**Pillar 4 — Aggressive Accretive Buybacks + Organic Deleveraging.** With **$1.5 billion remaining** under the expanded **$3.0 billion share repurchase authorization** ($444.7M / 6.2M shares already retired in 9M FY26), retiring stock at 10.4x FY27E EBITDA is massively accretive. Our Base Case deploys $2.42B into FY26E–FY30E buybacks (reducing basic shares by -13.6% from 195.9M to 169.3M) while simultaneously reducing Net Debt / Non-GAAP EBITDA from **1.94x (FY25A)** to net cash (**-0.03x**) by FY30E [ASSUMPTION].",
        "**Pillar 5 — Asymmetric Valuation Floor with Embedded SOTP Optionality ($87.71/sh).** At $62.28, COO trades at a 41% discount to pure-play ophthalmic peer Alcon (17.7x EV/EBITDA) and a 25% discount to the 9-peer MedTech median (14.0x). Our Sum-of-the-Parts cross-check (CVI at 15.5x + CSI at 10.5x - Corporate) yields **$87.71/sh** (+40.8%), demonstrating that investors receive CooperSurgical's $375M+ EBITDA franchise nearly for free — and providing an active floor if management or activists revisit strategic separation after Paragard competitive dynamics stabilize.",
    ]
    for tp in thesis_pillars:
        add_bullet_para(doc, tp, bullet_char="■ ")

    add_chart(doc, "chart_12_fcf_capex_inflection.png",
              "Figure 11 - The Core Free Cash Flow Inflection: MyDay CapEx Peak Drives FCF Surge (FY2022A–FY2030E)",
              "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")

    # =========================================================================
    # SECTION 2: COMPANY 101 (VERBATIM TASK 1 PROSE + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. COMPANY OVERVIEW, INDUSTRY & COMPETITIVE LANDSCAPE (COMPANY 101)", level=1)

    res_secs = split_md_by_h2(RESEARCH_MD)
    sec_order_charts = [
        ("1. COMPANY OVERVIEW", {
            "__AFTER__": ("chart_05_segment_mix_cvi_vs_csi.png",
                          "Figure 5 - Dual-Segment Architecture: CVI Profit Quality vs. CSI Amortization & 9M26 Litigation",
                          "COO FY2025 Form 10-K Note 12 & Q3 FY2026 Form 10-Q Note 11.")
        }),
        ("2. COMPANY HISTORY & 2025–2026 STRATEGIC INFLECTION", {
            "__AFTER__": ("chart_08_corporate_timeline_milestones.png",
                          "Figure 8 - CooperCompanies Corporate Milestones & 2025–2026 Activist/Governance Transformation",
                          "COO SEC Form 10-K & Form 8-K filings (2005–2026).")
        }),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", {}),
        ("4. PRODUCTS & SERVICES", {
            "__AFTER__": ("chart_07_cvi_specialty_mix_shift.png",
                          "Figure 7 - CooperVision Structural Mix Shift Toward High-Margin Toric & Multifocal Lenses (>50% Mix)",
                          "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
        }),
        ("5. CUSTOMERS & GO-TO-MARKET STRATEGY", {
            "__AFTER__": ("chart_06_cvi_regional_performance.png",
                          "Figure 6 - CooperVision Regional Revenue Mix: EMEA Surges to Parity with Americas",
                          "COO FY2024/FY2025 Form 10-K & Q3 FY2026 Form 10-Q MD&A.")
        }),
        ("6. INDUSTRY OVERVIEW", {
            "__AFTER__": ("chart_17_contact_lens_oligopoly_share.png",
                          "Figure 16 - Global Soft Contact Lens 4-Player Oligopoly Market Share (~$11.2B TAM, Est. 2026)",
                          "Internal estimates triangulated from JNJ, COO ($2.85B LTM), ALC & BLCO filings [ASSUMPTION].")
        }),
        ("7. COMPETITIVE LANDSCAPE", {
            "__AFTER__": ("chart_16_competitive_positioning_matrix.png",
                          "Figure 15 - Peer Positioning: COO Trades at Deep Discount Despite Top-Quartile Margin Profile",
                          "Yahoo Finance market data (2026-11-27), Comparable Companies tab & draft model.")
        }),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", {
            "__AFTER__": ("chart_15_tam_addressable_market.png",
                          "Figure 14 - Addressable Market Sizing: $21B+ Global TAM Across Vision & Women's Health",
                          "Internal TAM estimates triangulated from COO FY25 10-K, WHO data & peer filings [ASSUMPTION].")
        }),
        ("9. RISK ASSESSMENT", {}),
    ]
    for skey, hook in sec_order_charts:
        if skey in res_secs:
            add_sec_heading(doc, f"2.{sec_order_charts.index((skey, hook)) + 1} {skey.split('. ', 1)[1]}", level=2)
            render_md_section(doc, res_secs[skey])
            if "__AFTER__" in hook:
                img, cap, src = hook["__AFTER__"]
                add_chart(doc, img, cap, src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO MODELING", level=1)

    add_sec_heading(doc, "3.1 Historical Performance & Revenue Forecast Drivers (FY2022A–FY2030E)", level=2)
    add_body_para(
        doc,
        "Between FY2022 and FY2025, CooperCompanies compounded consolidated revenue at a **+7.3% CAGR** from **$3,308.4M** to **$4,092.4M**, supported by sustained CooperVision daily SiHy / Toric & Multifocal adoption (+6.9% CVI CAGR) and CooperSurgical M&A plus organic fertility expansion (+8.2% CSI CAGR). Through LTM Q3 FY2026, revenue reached **$4,236.9M** (+3.5% vs. FY25). Our FY2026E Base Case revenue estimate of **$4,240.3M** (+3.6% YoY; CVI **$2,834.4M**, CSI **$1,405.8M**) aligns directly with the midpoint of management's reaffirmed September 9 / October 27, 2026 guidance ($4,229M–$4,252M consolidated; CVI $2,828M–$2,842M; CSI $1,401M–$1,410M). Following completion of U.S. contact lens distributor destocking in Q4 FY2026, we model consolidated revenue reaccelerating to **+5.6% in FY2027E ($4,477.0M)** and **+6.2% in FY2028E ($4,752.6M)** before moderating conservatively to +5.8% (FY29E) and +5.3% (FY30E, **$5,298.0M**; 5Y FY25–FY30E CAGR of **+5.3%**) [ASSUMPTION]."
    )

    add_chart(doc, "chart_02_revenue_growth_trajectory.png",
              "Figure 2 - Consolidated Revenue & YoY Growth Trajectory (FY2022A–FY2030E)",
              "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Revenue by Product / Segment (Stacked Area, FY2022A–FY2030E)",
              "COO FY24/FY25 Form 10-K Note 12 (ASC 280), Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Consolidated Revenue by Geography (Stacked Bar, FY2022A–FY2030E)",
              "COO FY24/FY25 Form 10-K Note 12 Unaffiliated Sales, internal draft model [ASSUMPTION].")

    # Revenue Segment & Geography Table (from Revenue Model)
    cols_7 = [4, 5, 6, 8, 9, 10, 12]
    rev_hdrs = ["Segment / Geography ($M)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    rev_rows = [
        ["CVI — Toric & Multifocal"] + [fmt_n(ws_rev.cell(6, c).value) for c in cols_7],
        ["CVI — Sphere & Other"] + [fmt_n(ws_rev.cell(8, c).value) for c in cols_7],
        ["Total CooperVision (CVI)"] + [fmt_n(ws_rev.cell(10, c).value) for c in cols_7],
        ["CSI — Office & Surgical"] + [fmt_n(ws_rev.cell(14, c).value) for c in cols_7],
        ["CSI — Fertility"] + [fmt_n(ws_rev.cell(16, c).value) for c in cols_7],
        ["Total CooperSurgical (CSI)"] + [fmt_n(ws_rev.cell(18, c).value) for c in cols_7],
        ["Total Consolidated Revenue"] + [fmt_n(ws_rev.cell(22, c).value) for c in cols_7],
        ["United States (Unaffiliated)"] + [fmt_n(ws_rev.cell(26, c).value) for c in cols_7],
        ["Europe (EMEA)"] + [fmt_n(ws_rev.cell(27, c).value) for c in cols_7],
        ["Rest of World (APAC & Other)"] + [fmt_n(ws_rev.cell(28, c).value) for c in cols_7],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        col_widths=[2.20, 0.72, 0.72, 0.72, 0.71, 0.71, 0.71, 0.71],
        bold_rows={2, 5, 6}, highlight_rows={6}, font_size=7.6,
        caption="Table 1 - Revenue Disaggregation by Segment, Product & Geography ($M, FY2023A–FY2030E)",
        source="COO Revenue Model tab; FY24/FY25 Form 10-K Note 12; forward estimates [ASSUMPTION]."
    )

    add_sec_heading(doc, "3.2 Margin Expansion, GAAP vs. Non-GAAP Bridge & Strict SBC Discipline", level=2)
    add_body_para(
        doc,
        "Evaluating CooperCompanies' profitability requires explicit separation of GAAP and Non-GAAP operating metrics due to three structural/non-recurring accounting items verified in SEC filings: (1) **Non-Cash Acquisition Intangible Amortization** ($199.2M in FY25A; stepping down contractually per FY25 10-K Note 4 from $188.9M in FY26E to $161.4M in FY30E — ~90% inside CooperSurgical); (2) **Non-Recurring FY2026 Fertility Litigation Settlement** ($272.0M net recorded in 9M FY26 CSI SG&A, depressing FY26E GAAP EBIT margin to 14.1% vs. 20.5% underlying ex-litigation); and (3) **Non-Recurring Q3 FY2026 U.K. HMRC Tax Benefit** ($307.2M discrete release boosting FY26E GAAP Net Income to $610.3M / $3.13 EPS). Critically, unlike aggressive sell-side conventions, **we keep Stock-Based Compensation ($70.5M in FY25A; 1.6%–1.7% of revenue across FY26E–FY30E) strictly expensed inside both GAAP EBIT and DCF Unlevered Free Cash Flow**. As MyDay plant utilization scales, $50M in annualized OneCooper restructuring savings flow through SG&A (Core SG&A dropping from 38.2% in FY26E to 36.3% by FY30E), and fixed amortization shrinks as a share of sales, we model GAAP Gross Margin expanding +200 bps from 67.3% (FY26E) to **69.3% (FY30E)** and GAAP EBIT margin climbing to **26.0% ($1,375.0M)** by FY30E (Non-GAAP Diluted EPS growing from **$4.52 in FY26E** — exact midpoint of $4.51–$4.55 guidance — to **$6.77 by FY30E**) [ASSUMPTION]."
    )

    add_chart(doc, "chart_10_gross_margin_trajectory.png",
              "Figure 9 - GAAP Gross Margin Recovery & Manufacturing Scale Expansion (FY2022A–FY2030E)",
              "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 10 - Margin Expansion Bridge: GAAP EBIT, Non-GAAP EBIT & GAAP EBITDA (FY22A–FY30E)",
              "COO SEC filings & internal draft model [ASSUMPTION]. SBC strictly expensed.")
    add_chart(doc, "chart_13_gaap_to_nongaap_eps_bridge.png",
              "Figure 12 - GAAP vs. Non-GAAP Diluted EPS Reconciliation Trajectory (FY2024A–FY2030E)",
              "COO Q4 FY25 & Q3 FY26 Earnings Releases, FY25 10-K, internal draft model [ASSUMPTION].")

    add_sec_heading(doc, "3.3 Working Capital, Capital Allocation & Deleveraging Trajectory", level=2)
    add_body_para(
        doc,
        "Cooper's balance sheet transformation is anchored by moderating working capital intensity (DIO easing from ~225 days in FY26E to 205 days by FY30E as post-expansion inventory normalizes; DSO improving from 70 to 65 days) and declining CapEx intensity (10.8% FY24A -> 7.7% FY26E -> 5.8% FY30E) [ASSUMPTION]. Cash flow from operations rises from **$796.1M (FY25A)** and **$903.5M (FY26E)** to **$1,521.4M (FY30E)**, yielding **$4,869.7M** in cumulative 5-year Levered FCF (FY26E–FY30E). This cash generation easily supports **$2,420M in projected FY26E–FY30E share repurchases** (shrinking basic shares by 26.6M shares from 195.9M to 169.3M) while paying down **$1,400M of net debt**, driving Net Debt / Non-GAAP EBITDA from **1.94x (FY25A)** to **-0.03x (net cash)** by FY30E — with zero balance sheet stress around the routine December 2026 $550M term loan refinancing."
    )

    add_chart(doc, "chart_25_working_capital_cycle.png",
              "Figure 17 - Working Capital Cycle Efficiency: Inventory & Receivables Normalization (FY22A–FY30E)",
              "COO Balance Sheet & Income Statement tabs (FY22A–FY30E) [ASSUMPTION].")
    add_chart(doc, "chart_26_deleveraging_share_buybacks.png",
              "Figure 18 - Dual Balance Sheet Catalyst: Rapid Deleveraging Alongside $2.4B+ Buybacks",
              "COO FY24/FY25 Form 10-K, Q3 FY26 Form 10-Q, internal draft model [ASSUMPTION].")

    add_sec_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_para(
        doc,
        "Our workbook incorporates a single live `Scenarios!Case` selector (`1=Bear, 2=Base, 3=Bull`) driving all operating statements, working capital, capital allocation, and DCF outputs simultaneously (with Balance Sheet Check = $0.00 verified across all three scenarios). Under our **Bear Case ($52.77 -> $53.00, -14.9%, 25% prob.)**, U.S./APAC contact lens pressure caps consolidated 5Y revenue CAGR at +2.5%, Miudella causes negative CSI Office & Surgical growth in FY27E, gross margin stalls at 66.5%, and FY26–28E FCF misses guidance at $1,915M. Under our **Bull Case ($112.80 -> $113.00, +81.4%, 20% prob.)**, MyDay/MiSight accelerate consolidated CAGR to +7.0%, Executive Chair Rosebrough's operational overhaul expands GAAP EBIT margin to 30.1% by FY30E, cumulative FY26–28E FCF exceeds $3.02B, and multiples re-rate toward 14.5x–15.0x EBITDA."
    )
    add_chart(doc, "chart_14_scenario_revenue_fcf.png",
              "Figure 13 - Bear / Base / Bull Scenario Outcomes (Prob.-Weighted Expected Value: $81.20 / +30.4%)",
              "COO integrated financial model Scenarios & Valuation Summary tabs [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 + EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    val_secs = split_md_by_h2(VALUATION_MD)
    val_hooks = {
        "3. DISCOUNTED CASH FLOW (DCF) ANALYSIS": [
            ("chart_29_dcf_value_bridge_waterfall.png",
             "Figure 20 - DCF Perpetuity Enterprise-to-Equity Value Bridge ($M, EOY Discounting)",
             "COO Financial Model DCF tab (Q3 FY26 BS cash/debt, 191.68M TSM diluted shares)."),
            ("chart_28_dcf_sensitivity_heatmap.png",
             "Figure 19 - DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate ($/share, Base = $79.95)",
             "COO Financial Model DCF tab (Live SUMPRODUCT grid; centered on WACC 8.30%, g 2.75%; Current Price $62.28)."),
        ],
        "4. COMPARABLE COMPANY ANALYSIS (OPHTHALMIC & MEDTECH PEERS)": [
            ("chart_31_peer_multiples_comparison.png",
             "Figure 21 - Ophthalmic & MedTech Peer Multiples: COO Trades at Bottom of Peer Range",
             "Yahoo Finance market data (2026-11-27), Comparable Companies tab (HOLX excluded — delisted)."),
        ],
        "5. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK & VALUATION RECONCILIATION": [
            ("chart_32_valuation_football_field.png",
             "Figure 22 - Valuation Football Field: Multi-Methodology Convergence Around $83.00 Target",
             "COO Financial Model Valuation Summary tab; Yahoo Finance 52-week range as of 2026-11-27."),
        ],
    }
    for idx_v, (vkey, vbody) in enumerate(val_secs.items()):
        if vkey == "PREAMBLE":
            continue
        add_sec_heading(doc, f"4.{idx_v} {vkey.split('. ', 1)[1] if '. ' in vkey else vkey}", level=2)
        render_md_section(doc, vbody)
        if vkey in val_hooks:
            for img, cap, src in val_hooks[vkey]:
                add_chart(doc, img, cap, src)

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: EXTENDED 3-STATEMENT FINANCIAL MODEL TABLES (FY2022A–FY2030E)", level=1)

    app_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    app_hdrs = ["Line Item ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "LTM", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    w_app = [1.80] + [0.54] * 10

    # A1: Full Income Statement
    is_app_rows = [
        ["Revenue (Net Sales)"] + [fmt_n(ws_is.cell(5, c).value) for c in app_cols],
        ["Cost of Sales (COGS)"] + [fmt_n(ws_is.cell(7, c).value) for c in app_cols],
        ["Gross Profit"] + [fmt_n(ws_is.cell(8, c).value) for c in app_cols],
        ["Gross Margin %"] + [fmt_p(ws_is.cell(9, c).value) for c in app_cols],
        ["Core SG&A Expense"] + [fmt_n(ws_is.cell(10, c).value) for c in app_cols],
        ["Fertility Litigation (One-Time)"] + [fmt_n(ws_is.cell(11, c).value) for c in app_cols],
        ["Research & Development"] + [fmt_n(ws_is.cell(13, c).value) for c in app_cols],
        ["Amortization of Intangibles"] + [fmt_n(ws_is.cell(14, c).value) for c in app_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_n(ws_is.cell(16, c).value) for c in app_cols],
        ["GAAP Operating Margin %"] + [fmt_p(ws_is.cell(17, c).value) for c in app_cols],
        ["Interest Expense"] + [fmt_n(ws_is.cell(18, c).value) for c in app_cols],
        ["Other Expense / (Income)"] + [fmt_n(ws_is.cell(19, c).value) for c in app_cols],
        ["Income Taxes (incl. FY26 HMRC)"] + [fmt_n(ws_is.cell(21, c).value) for c in app_cols],
        ["GAAP Net Income"] + [fmt_n(ws_is.cell(23, c).value) for c in app_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(28, c).value) for c in app_cols],
        ["GAAP EBITDA (SBC Expensed)"] + [fmt_n(ws_is.cell(34, c).value) for c in app_cols],
        ["Non-GAAP Operating Income"] + [fmt_n(ws_is.cell(42, c).value) for c in app_cols],
        ["Non-GAAP Net Income"] + [fmt_n(ws_is.cell(49, c).value) for c in app_cols],
        ["Non-GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(50, c).value) for c in app_cols],
    ]
    add_styled_table(doc, app_hdrs, is_app_rows, col_widths=w_app, bold_rows={0, 2, 8, 13, 15, 17, 18}, highlight_rows={8, 13, 18}, font_size=6.6,
                     caption="Table A1 - Consolidated Income Statement & Non-GAAP Reconciliation ($M, except EPS)",
                     source="COO_Financial_Model_2026-11-30.xlsx (Income Statement tab); SEC 10-K/10-Q filings; [ASSUMPTION].")

    # A2: Cash Flow Statement
    cf_app_rows = [
        ["GAAP Net Income"] + [fmt_n(ws_cf.cell(6, c).value) for c in app_cols],
        ["Depreciation & Amortization"] + [fmt_n(ws_cf.cell(7, c).value) for c in app_cols],
        ["Stock-Based Compensation"] + [fmt_n(ws_cf.cell(8, c).value) for c in app_cols],
        ["Deferred Taxes & Other Non-Cash"] + [fmt_n(float(ws_cf.cell(9, c).value) + float(ws_cf.cell(10, c).value)) for c in app_cols],
        ["Working Capital Changes"] + [fmt_n(sum(float(ws_cf.cell(r, c).value) for r in (11, 12, 13, 14))) for c in app_cols],
        ["Cash from Operations (CFO)"] + [fmt_n(ws_cf.cell(15, c).value) for c in app_cols],
        ["Capital Expenditures"] + [fmt_n(ws_cf.cell(17, c).value) for c in app_cols],
        ["Acquisitions & Other CFI"] + [fmt_n(ws_cf.cell(18, c).value) for c in app_cols],
        ["Cash from Investing (CFI)"] + [fmt_n(ws_cf.cell(19, c).value) for c in app_cols],
        ["Net Debt Issued / (Repaid)"] + [fmt_n(float(ws_cf.cell(21, c).value) + float(ws_cf.cell(22, c).value)) for c in app_cols],
        ["Share Repurchases"] + [fmt_n(ws_cf.cell(23, c).value) for c in app_cols],
        ["Cash from Financing (CFF)"] + [fmt_n(ws_cf.cell(25, c).value) for c in app_cols],
        ["Ending Cash & Equivalents"] + [fmt_n(ws_cf.cell(28, c).value) for c in app_cols],
        ["Levered Free Cash Flow (FCF)"] + [fmt_n(ws_cf.cell(32, c).value) for c in app_cols],
        ["FCF Margin %"] + [fmt_p(ws_cf.cell(33, c).value) for c in app_cols],
    ]
    add_styled_table(doc, app_hdrs, cf_app_rows, col_widths=w_app, bold_rows={5, 8, 11, 12, 13}, highlight_rows={5, 13}, font_size=6.6,
                     caption="Table A2 - Consolidated Cash Flow Statement & Free Cash Flow Summary ($M)",
                     source="COO_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab); SEC 10-K/10-Q filings; [ASSUMPTION].")

    # A3: Balance Sheet & Credit Summary
    bs_hdrs = ["Balance Sheet ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_app_rows = [
        ["Cash & Equivalents"] + [fmt_n(ws_bs.cell(6, c).value) for c in app_cols],
        ["Accounts Receivable, Net"] + [fmt_n(ws_bs.cell(7, c).value) for c in app_cols],
        ["Inventories"] + [fmt_n(ws_bs.cell(8, c).value) for c in app_cols],
        ["Total Current Assets"] + [fmt_n(ws_bs.cell(10, c).value) for c in app_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_n(ws_bs.cell(11, c).value) for c in app_cols],
        ["Goodwill & Other Intangibles"] + [fmt_n(float(ws_bs.cell(12, c).value) + float(ws_bs.cell(13, c).value)) for c in app_cols],
        ["Deferred Tax & Other Assets"] + [fmt_n(float(ws_bs.cell(14, c).value) + float(ws_bs.cell(15, c).value)) for c in app_cols],
        ["TOTAL ASSETS"] + [fmt_n(ws_bs.cell(17, c).value) for c in app_cols],
        ["Total Current Liabilities"] + [fmt_n(ws_bs.cell(24, c).value) for c in app_cols],
        ["Long-Term Debt"] + [fmt_n(ws_bs.cell(26, c).value) for c in app_cols],
        ["TOTAL LIABILITIES"] + [fmt_n(ws_bs.cell(31, c).value) for c in app_cols],
        ["TOTAL STOCKHOLDERS' EQUITY"] + [fmt_n(ws_bs.cell(38, c).value) for c in app_cols],
        ["Balance Sheet Check (= 0.0)"] + [fmt_n(ws_bs.cell(40, c).value) for c in app_cols],
        ["Total Gross Debt (excl. Op. Leases)"] + [fmt_n(ws_bs.cell(43, c).value) for c in app_cols],
        ["Net Debt"] + [fmt_n(ws_bs.cell(44, c).value) for c in app_cols],
        ["Net Debt / Non-GAAP EBITDA"] + [fmt_x(ws_bs.cell(47, c).value) for c in app_cols],
        ["Ending Basic Shares (M)"] + [fmt_n(ws_bs.cell(50, c).value) for c in app_cols],
    ]
    add_styled_table(doc, bs_hdrs, bs_app_rows, col_widths=w_app, bold_rows={3, 7, 10, 11, 12, 14, 15}, highlight_rows={7, 12, 15}, font_size=6.6,
                     caption="Table A3 - Consolidated Balance Sheet & Leverage Metrics ($M, Balance Check = 0.00 Every Period)",
                     source="COO_Financial_Model_2026-11-30.xlsx (Balance Sheet tab); SEC 10-K/10-Q filings; [ASSUMPTION].")

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    if "10. DATA SOURCES & REFERENCES" in res_secs:
        render_md_section(doc, res_secs["10. DATA SOURCES & REFERENCES"])

    # Appendix C: Disclosures & Important Disclaimers (MANDATORY)
    add_sec_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally, emailed to clients, or relied upon for trading decisions prior to independent human review.",
        "**Not Investment Advice:** This internal draft does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. The standardized rating scale (Buy >= +15%, Hold -10% to +15%, Sell <= -10% 12-month expected return) reflects internal analytical methodology only.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumptions Notice:** All historical financial figures are sourced directly from The Cooper Companies, Inc. SEC EDGAR filings (FY2024 Form 10-K, FY2025 Form 10-K, Q3 FY2026 Form 10-Q, FY2026 DEF 14A, and 2025–2026 Form 8-Ks) and live Yahoo Finance market data as of market close November 27, 2026. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow. Forward financial forecasts, market share estimates, and valuation multiples represent illustrative draft analyst assumptions ([ASSUMPTION]) subject to human review and revision.",
        "**Valuation & Model Verification Audit Trail:** Companion Excel workbook COO_Financial_Model_2026-11-30.xlsx (1,443 live formulas, zero What-If data tables) passed automated LibreOffice formula recalculation (0 errors, 0 uncached formulas, Balance Sheet Check = 0.00 across Bear, Base, and Bull scenarios), DCF structural validation (validate_dcf.py PASS; TV% of EV = 79.9% disclosed transparently without assumption tuning), and live 3-pillar SEC EDGAR / market data / cross-artifact verification (verify_coverage.py).",
    ]
    for d in disclosures:
        add_bullet_para(doc, d, bullet_char="• ", space_after=4.0, size=8.6)

    sign_rows = [
        ["Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Review:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Report Draft Date:", "November 30, 2026 (Market Close: November 27, 2026)"],
        ["Distribution Status:", "DRAFT — INTERNAL ANALYST REVIEW ONLY (NOT FOR EXTERNAL DISTRIBUTION)"],
    ]
    add_styled_table(doc, ["Sign-Off Field", "Status / Attribution"], sign_rows, col_widths=[2.3, 4.9], bold_rows={3}, font_size=8.3)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
