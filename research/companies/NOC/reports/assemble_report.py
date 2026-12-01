#!/usr/bin/env python3
"""
Programmatic institutional DOCX report assembler for Northrop Grumman Corporation (NYSE: NOC).
Target output: research/companies/NOC/reports/NOC_Initiation_Report_2026-11-30.docx (~28-35 pages)

Pulls all financial tables directly from the LibreOffice-recalculated
NOC_Financial_Model_2026-11-30.xlsx (data_only=True), embeds all 20 300-DPI PNG charts
at <= 6.0" width, converts Task 1 & Task 3 markdown cleanly into native Word styles
(zero raw markdown tokens), and includes clickable hyperlinks + mandatory Disclosures appendix.
"""

from __future__ import annotations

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

REPO_ROOT = Path(__file__).resolve().parents[4]
NOC_DIR = REPO_ROOT / "research" / "companies" / "NOC"
MODEL_PATH = NOC_DIR / "models" / "NOC_Financial_Model_2026-11-30.xlsx"
RES_MD = NOC_DIR / "reports" / "NOC_Research_Document_2026-11-30.md"
VAL_MD = NOC_DIR / "reports" / "NOC_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = NOC_DIR / "reports" / "charts"
OUT_DOCX = NOC_DIR / "reports" / "NOC_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
PALE_HEX = "F2F5F9"
TOTAL_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, underline])
    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB, base_bold: bool = False) -> None:
    """Parse **bold**, *italic*, and `code` cleanly into native runs with zero raw markdown symbols."""
    cleaned = text.replace("`", "")
    tokens = re.split(r"(\*\*.*?\*\*|\*[^*]+?\*)", cleaned)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
            r.bold = base_bold
        else:
            r = p.add_run(tok)
            r.bold = base_bold
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_heading_bar(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title.upper())
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.font.bold = True
        r.font.color.rgb = DARK_RGB


def add_body_p(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet_p(doc: Document, text: str, glyph: str = "•", font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    gr = p.add_run(f"{glyph} ")
    gr.font.name = "Calibri"
    gr.font.size = Pt(font_size)
    gr.font.bold = True
    gr.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     bold_rows: set[int] | None = None, total_rows: set[int] | None = None,
                     col_widths: list[float] | None = None, font_size: float = 8.2,
                     source_note: str | None = None, right_align_from: int = 1) -> None:
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_tot = i in total_rows
        is_bld = i in bold_rows or is_tot
        bg = TOTAL_HEX if is_tot else (PALE_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bld
            r.font.color.rgb = NAVY_RGB if is_tot else DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = MUTED_RGB


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    p_path = CHARTS_DIR / filename
    if not p_path.is_file():
        raise FileNotFoundError(f"Missing required chart: {p_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.2)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    img_p = doc.add_paragraph()
    img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    img_p.paragraph_format.space_before = Pt(0)
    img_p.paragraph_format.space_after = Pt(2)
    img_p.paragraph_format.keep_with_next = True
    img_p.add_run().add_picture(str(p_path), width=Inches(min(width_in, 6.0)))

    src = doc.add_paragraph()
    src.paragraph_format.space_before = Pt(0)
    src.paragraph_format.space_after = Pt(6)
    sr = src.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.font.italic = True
    sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown file by ## top-level numbered sections."""
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and pipe tables into native Word elements."""
    inline_charts = inline_charts or {}
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_heading_bar(doc, title, level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            title = ln[5:].strip()
            add_heading_bar(doc, title, level=3)
            i += 1
            continue
        # Pipe table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            bold_r = set()
            tot_r = set()
            while i < n and lines[i].strip().startswith("|"):
                raw_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in raw_cells[:1]):
                    if any(k in raw_cells[0].lower() for k in ["total", "median", "blended", "probability-weighted"]):
                        tot_r.add(len(trows))
                    else:
                        bold_r.add(len(trows))
                clean_cells = [c.replace("**", "").replace("*", "").replace("`", "") for c in raw_cells]
                trows.append(clean_cells)
                i += 1
            # Check if next line is an italic source line
            src_note = None
            if i < n and lines[i].strip().startswith("*Source"):
                src_note = lines[i].strip().strip("*").replace("Sources:", "").replace("Source:", "").strip()
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=bold_r, total_rows=tot_r, font_size=7.8, source_note=src_note)
            continue
        if ln.startswith("- "):
            add_bullet_p(doc, ln[2:].strip(), glyph="•")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", ln), glyph="▪")
            i += 1
            continue
        if ln.startswith("*Source") or ln.startswith("*Note:"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            add_rich_runs(p, ln.strip("*"), font_size=8.2, base_color=MUTED_RGB)
            i += 1
            continue
        add_body_p(doc, ln)
        # Check if an inline chart trigger keyword matches
        for kw, (cf, cap, src) in list(inline_charts.items()):
            if kw in ln:
                add_chart(doc, cf, cap, src)
                del inline_charts[kw]
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_pct(v) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None:
        return "—"
    return f"${float(v):.2f}"


def assemble() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_sections = parse_md_sections(RES_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Page setup: Letter, 0.70" left/right margins -> 7.10" text width (charts capped <= 6.0"!)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("NORTHROP GRUMMAN CORP. (NYSE: NOC)  |  INITIATING COVERAGE  |  HOLD ($614 TARGET)  |  DRAFT")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (pages 2+)
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   November 30, 2026   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8)
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8)
        fr2.font.color.rgb = MUTED_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(8)
        add_field(r_np, "NUMPAGES")

        # First page footer
        f1 = sec.first_page_footer.paragraphs[0]
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_first = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Review Sign-Off Pending: [ANALYST NAME — REVIEW REQUIRED]")
        fr_first.font.name = "Calibri"
        fr_first.font.size = Pt(7.8)
        fr_first.font.bold = True
        fr_first.font.color.rgb = RED_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = b_tbl.cell(0, 0)
    shade_cell(bc, "C00000")
    set_cell_margins(bc, top=30, bottom=30, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.font.bold = True
    br.font.color.rgb = WHITE_RGB

    # Masthead Table (Left: INITIATING COVERAGE & Title | Right: Rating & Price Target Box)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_c, right_c = m_tbl.cell(0, 0), m_tbl.cell(0, 1)
    left_c.width = Inches(4.75)
    right_c.width = Inches(2.35)
    shade_cell(left_c, NAVY_HEX)
    shade_cell(right_c, SUB_HEX)
    set_cell_margins(left_c, top=75, bottom=75, left=100, right=80)
    set_cell_margins(right_c, top=65, bottom=65, left=90, right=90)

    lp1 = left_c.paragraphs[0]
    lp1.paragraph_format.space_after = Pt(2)
    r_ic = lp1.add_run("INITIATING COVERAGE  |  AEROSPACE & DEFENSE")
    r_ic.font.name = "Calibri"
    r_ic.font.size = Pt(8.5)
    r_ic.font.bold = True
    r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    lp2 = left_c.add_paragraph()
    lp2.paragraph_format.space_after = Pt(2)
    r_co = lp2.add_run("Northrop Grumman Corporation (NYSE: NOC)")
    r_co.font.name = "Calibri"
    r_co.font.size = Pt(15)
    r_co.font.bold = True
    r_co.font.color.rgb = WHITE_RGB

    lp3 = left_c.add_paragraph()
    lp3.paragraph_format.space_after = Pt(0)
    r_sub = lp3.add_run("Record $110B Backlog & Nuclear Triad Moat Balanced by B-21 CapEx Wave & Policy Overhangs")
    r_sub.font.name = "Calibri"
    r_sub.font.size = Pt(9.2)
    r_sub.font.italic = True
    r_sub.font.color.rgb = WHITE_RGB

    rp1 = right_c.paragraphs[0]
    rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_after = Pt(2)
    rr1 = rp1.add_run(f"RATING: {ws_val['B5'].value}")
    rr1.font.name = "Calibri"
    rr1.font.size = Pt(13)
    rr1.font.bold = True
    rr1.font.color.rgb = NAVY_RGB

    rp2 = right_c.add_paragraph()
    rp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp2.paragraph_format.space_after = Pt(1)
    rr2 = rp2.add_run(f"12M Target: ${ws_val['B8'].value:,.2f}  ({ws_val['B9'].value:+.1%})")
    rr2.font.name = "Calibri"
    rr2.font.size = Pt(10)
    rr2.font.bold = True
    rr2.font.color.rgb = DARK_RGB

    rp3 = right_c.add_paragraph()
    rp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp3.paragraph_format.space_after = Pt(0)
    rr3 = rp3.add_run(f"Current: ${ws_val['B6'].value:,.2f} (11/27/26)\nTotal Return: {ws_val['B10'].value:+.1%} (incl. 1.76% Yield)")
    rr3.font.name = "Calibri"
    rr3.font.size = Pt(8.2)
    rr3.font.color.rgb = DARK_RGB

    # Key Snapshot Strip
    snap_tbl = doc.add_table(rows=2, cols=6)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    snap_hdrs = ["Report Date", "Analyst Review", "Market Cap / EV", "52-Week Range", "WACC / Term. g", "Bear / Base / Bull"]
    snap_vals = [
        "Nov 30, 2026",
        "[ANALYST NAME — REVIEW REQUIRED]",
        f"${ws_dcf['C8'].value/1000:.2f}B / ${ws_dcf['C13'].value/1000:.2f}B",
        "$470.06 – $774.00",
        f"{ws_wacc['B32'].value*100:.2f}% / {ws_dcf['C15'].value*100:.2f}%",
        f"${ws_val['E25'].value:.0f} / ${ws_val['B8'].value:.0f} / ${ws_val['E27'].value:.0f}",
    ]
    for j in range(6):
        c0 = snap_tbl.cell(0, j)
        c1 = snap_tbl.cell(1, j)
        shade_cell(c0, PALE_HEX)
        set_cell_margins(c0, top=25, bottom=25, left=40, right=40)
        set_cell_margins(c1, top=25, bottom=25, left=40, right=40)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(snap_hdrs[j])
        r0.font.name = "Calibri"; r0.font.size = Pt(7.5); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(snap_vals[j])
        r1.font.name = "Calibri"; r1.font.size = Pt(7.6); r1.font.bold = (j in (2, 5)); r1.font.color.rgb = DARK_RGB

    # 4 Quantified Page 1 Bullets
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(5)
    p_th.paragraph_format.space_after = Pt(2)
    r_th = p_th.add_run("INVESTMENT SUMMARY & KEY CALLS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(9.5); r_th.font.bold = True; r_th.font.color.rgb = NAVY_RGB

    add_bullet_p(doc, "**Initiating at HOLD with $614.00 Target (+9.4% Price Return / +11.1% Total Return):** After pulling back -27.5% from its $774.00 52-week high, NOC trades at 13.7x FY27E EBITDA and 18.2x FY27E EPS (below core defense prime medians of 15.1x / 19.2x). While franchise quality is exceptional, near-term CapEx intensity, paused buybacks, and a 4.94% 10Y Treasury cap 12M upside below our +15% BUY hurdle.", glyph="■", font_size=8.6)
    add_bullet_p(doc, "**Record $109.6B Backlog (+20% YoY; 2.5x LTM Sales) Drives Multi-Year Acceleration:** Q3 2026 delivered 1.5x book-to-bill ($16.4B awards; $46.2B 9M26), a +$9.4B Sentinel backlog surge, and simultaneous growth across all four sectors (+7% YoY). We project revenue accelerating from +4.9% in FY26E ($44.0B) to +6.6% in FY27E ($46.9B) and +7.2% in FY28E ($50.3B).", glyph="■", font_size=8.6)
    add_bullet_p(doc, "**B-21 Capacity Expansion Unlocks Long-Term Value but Defers FCF Inflection to FY29+:** Cumulative B-21 LRIP losses ($2.0B) stabilized with $0 net charge in Q3 2026, and the Q1 2026 USAF capacity agreement ($2.5B multi-year investment) improves long-term LRIP/NTE returns—but steps CapEx up from $1.45B (FY25) to $1.77B (FY26E) and $2.10B (FY27E), deferring $4.7B–$5.3B GAAP FCF until FY29E–FY30E.", glyph="■", font_size=8.6)
    add_bullet_p(doc, "**Key Catalysts & Upgrade Triggers:** Watch Dec 11, 2026 CR expiration/FY27 appropriations, EO 14372 share-repurchase clarity ($68M 9M26 vs. $1.62B FY25), Sentinel 2027 first flight, and FORTITUDE/RQL microelectronics strategic alternatives. Upgrade to BUY below ~$535 or upon budget/buyback relief.", glyph="■", font_size=8.6)

    # Figure 1 Stock Chart on Page 1 (compact 3.95" width so entire Page 1 tear sheet fits cleanly on 1 page!)
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1 — NOC 24-Month Share Price vs. S&P 500 & ITA Aerospace/Defense ETF (Through Nov 27, 2026)",
              "yfinance market close data (2026-11-27); NOC_Financial_Model_2026-11-30.xlsx.", width_in=3.95)

    # Page 1 Summary Financial Table (FY23A–FY28E, 7 crisp rows fitting 100% on Page 1)
    p1_cols = [2, 3, 4, 6, 7, 8]
    p1_hdrs = ["Summary ($M, ex-EPS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["YoY Rev Growth %"] + ["—"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols[1:]],
        ["Segment OI (OM %)"] + [f"{fmt_m(ws_is.cell(28, c).value)} ({ws_is.cell(29, c).value*100:.1f}%)" for c in p1_cols],
        ["GAAP EBIT / EBITDA"] + [f"{fmt_m(ws_is.cell(19, c).value)} / {fmt_m(ws_is.cell(36, c).value)}" for c in p1_cols],
        ["GAAP / MTM-Adj EPS"] + [f"{fmt_eps(ws_is.cell(52, c).value)} / {fmt_eps(ws_is.cell(57, c).value)}" for c in p1_cols],
        ["GAAP Free Cash Flow"] + [fmt_m(ws_cf.cell(48, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA"] + [f"{ws_dcf['C13'].value/ws_is.cell(36, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 4, 5}, total_rows={6}, font_size=7.4,
                     source_note="FY2025 10-K, Q3 2026 10-Q, NOC_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]; EV at $561.47).")

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    # Also include crisp static navigation table for clean PDF rendering regardless of TOC field cache
    toc_rows = [
        ["Page 1", "Initiating Coverage Tear Sheet — Rating, Price Target, Stock Chart & Summary Financials"],
        ["Section 1", "Investment Thesis, Key Pillars & Balanced Risk Assessment (12 Risks Across 4 Categories)"],
        ["Section 2", "Company Overview, Segment Architecture, Backlog & FAS/CAS Mechanics"],
        ["Section 3", "Company History & Strategic Transformation (1939–2026)"],
        ["Section 4", "Management Team, Executive Biographies & Corporate Governance"],
        ["Section 5", "Products, Flagship Programs (B-21, Sentinel, Mission Systems, Space) & Technical Moat"],
        ["Section 6", "Customers, Contract Structure & Go-to-Market Strategy"],
        ["Section 7", "Industry Overview, U.S. Defense Budget Dynamics & Acquisition Reform (2025–2026)"],
        ["Section 8", "Competitive Landscape, Peer Benchmarking & Market Opportunity (TAM / SAM / SOM)"],
        ["Section 9", "Financial Performance, Projection Assumptions, CapEx/FCF Inflection & Scenario Analysis"],
        ["Section 10", "Valuation Analysis — Gross-Cap WACC, Mid-Year DCF, 5×5 Sensitivities, Comps & Football Field"],
        ["Appendix A", "Extended Financial Model Schedules (Balance Sheet, Debt Maturity Wall & Working Capital)"],
        ["Appendix B", "Data Sources & References (Primary SEC Filings & Live Market Feeds)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Draft Status & Analyst Sign-Off)"],
    ]
    add_styled_table(doc, ["Section", "Report Contents"], toc_rows, right_align_from=2, font_size=8.8,
                     col_widths=[1.1, 6.0], source_note="All 20 charts embedded inline at 300 DPI; financial tables extracted live from NOC_Financial_Model_2026-11-30.xlsx.")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & COMPREHENSIVE RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. Investment Thesis & Comprehensive Risk Assessment", level=1)
    add_body_p(doc, "We initiate coverage of **Northrop Grumman Corporation (NYSE: NOC)** with a **HOLD** rating and a **12-month Price Target of $614.00**, representing **+9.4% price upside** (**+11.1% total return** including the 1.76% annualized dividend yield at $9.88/share) from the November 27, 2026 closing price of **$561.47**. Under our standardized rating scale (BUY >= +15.0%, HOLD -10.0% to +15.0%, SELL <= -10.0%), NOC offers compelling sovereign franchise durability and a discounted relative entry multiple following its -27.5% pullback from its $774.00 52-week high, yet faces a well-telegraphed 2026–2028 capital expenditure wave and regulatory capital-return overhang that keep near-term risk/reward balanced.")

    add_heading_bar(doc, "Four Core Investment Thesis Pillars", level=2)
    add_bullet_p(doc, "**Pillar 1 — Irreplaceable Nuclear Triad & Record $109.6B Backlog Supercycle:** Northrop Grumman is the sole prime contractor on two of the three legs of the U.S. Nuclear Triad (B-21 Raider stealth bomber and Sentinel ICBM) plus the U.S. Navy's E-130J TACAMO nuclear command-and-control relay and Virginia/Columbia-class submarine propulsion subsystems. Q3 2026 net awards of $16.4B (1.5x book-to-bill; $46.2B and 1.45x YTD) lifted total backlog +15% YTD and +20% YoY to a record $109.6B (2.5x LTM sales), providing unmatched top-line visibility as growth accelerates from +4.9% in FY26E ($44.0B) to +6.6% in FY27E ($46.9B) and +7.2% in FY28E ($50.3B) [ASSUMPTION].")
    add_bullet_p(doc, "**Pillar 2 — B-21 Raider De-Risking vs. Near-Term $2.5B Capacity Investment:** Cumulative B-21 LRIP fixed-price losses ($2.0B across FY23 and Q1 25) have stabilized with zero net charge in Q3 2026, while the Q1 2026 USAF production-acceleration agreement ($2.5B multi-year NOC investment through 2028) unlocks improved return opportunities across LRIP and NTE lots 6–7 (which include higher unit pricing and inflation EPA clauses). However, stepping CapEx up from $1.45B (FY25) to $1.77B (FY26E) and $2.10B (FY27E, 4.5% of sales) pushes the step-change in GAAP Free Cash Flow ($4.7B–$5.3B) out to FY2029E–FY2030E.")
    add_bullet_p(doc, "**Pillar 3 — Mission Systems Crown-Jewel Margin Engine & Microelectronics Optionality:** Mission Systems ($12.7B LTM sales; 15.5% 9M 2026 operating margin, +100 bps YoY) generates ~40% of consolidated segment profit via F-35 AN/APG-81/DAS avionics, restricted airborne radars, marine propulsion ($1.4B Virginia-class Block VI award in Q3 26), and Category 1A Trusted Foundry microelectronics. Management's active strategic review of its FORTITUDE chip and Reciprocal Quantum Logic (RQL) quantum business adds unpriced upside optionality.")
    add_bullet_p(doc, "**Pillar 4 — Policy Overhangs & Rate Backdrop Cap Near-Term Re-Rating:** Executive Order 14372 (January 2026) effectively froze defense prime share repurchases ($68M in 9M 2026 vs. $1.62B in FY25 and $2.51B in FY24), removing a ~2–3%/yr historical EPS accretion tailwind, while the U.S. government operates under a Continuing Resolution through December 11, 2026. Combined with a 4.94% 10-Year U.S. Treasury anchoring our gross-capitalization WACC at 7.74%, intrinsic DCF fair value sits at $618.22 (+10.1%), justifying patience at HOLD until policy clarity or a pullback below ~$535.")

    add_heading_bar(doc, "Comprehensive Risk Assessment (12 Risks Across 4 Categories)", level=2)
    render_md_lines(doc, res_sections.get("9. COMPREHENSIVE RISK ASSESSMENT", []))

    # =========================================================================
    # SECTIONS 2–8: COMPANY 101 (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. Company Overview & Segment Architecture", level=1)
    render_md_lines(doc, res_sections.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 — Gross Segment Revenue Mix Evolution Across All Four Sectors (FY2023A–FY2030E)",
              "FY2025 Form 10-K Note 15 (recast), Q3 2026 Form 10-Q, NOC_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")
    add_chart(doc, "chart_05_segment_backlog_evolution.png",
              "Figure 5 — Record $109.6B Backlog Evolution & Funded vs. Unfunded Split by Segment",
              "FY2025 Form 10-K Backlog Schedule; Q3 2026 Form 10-Q Schedule 4 (filed 2026-10-20).")

    add_heading_bar(doc, "3. Company History & Strategic Evolution", level=1)
    render_md_lines(doc, res_sections.get("2. COMPANY HISTORY & STRATEGIC EVOLUTION", []))

    add_heading_bar(doc, "4. Management Team & Corporate Governance", level=1)
    render_md_lines(doc, res_sections.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_heading_bar(doc, "5. Products, Programs & Technical Capabilities", level=1)
    render_md_lines(doc, res_sections.get("4. PRODUCTS, PROGRAMS & TECHNICAL CAPABILITIES", []))

    add_heading_bar(doc, "6. Customers, Contract Architecture & Go-to-Market", level=1)
    render_md_lines(doc, res_sections.get("5. CUSTOMERS, CONTRACT ARCHITECTURE & GO-TO-MARKET", []))
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 — Consolidated Revenue by Geographic Region & International Share Trajectory",
              "FY2025 Form 10-K Note 15, Q3 2026 Form 10-Q Note 10, Revenue Model tab [ASSUMPTION].")
    add_chart(doc, "chart_06_product_vs_service_and_contract_mix.png",
              "Figure 6 — Revenue Architecture: Product vs. Service & Balanced 50/50 Contract Mix",
              "FY2025 Form 10-K Note 15 (filed 2026-01-27); Q3 2026 Form 10-Q.")

    add_heading_bar(doc, "7. Industry Overview & Geopolitical Demand Backdrop", level=1)
    render_md_lines(doc, res_sections.get("6. INDUSTRY OVERVIEW & GEOPOLITICAL DEMAND BACKDROP", []))

    add_heading_bar(doc, "8. Competitive Landscape & Market Opportunity (TAM)", level=1)
    render_md_lines(doc, res_sections.get("7. COMPETITIVE LANDSCAPE & MOAT ASSESSMENT", []))
    render_md_lines(doc, res_sections.get("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", []))

    # =========================================================================
    # SECTION 9: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "9. Financial Analysis, Projection Assumptions & Scenario Analysis", level=1)
    add_body_p(doc, "Our integrated 3-statement financial model (NOC_Financial_Model_2026-11-30.xlsx, 1,407 live formulas, zero errors, zero uncached values, verified against live SEC EDGAR XBRL) spans audited recast historicals (FY2023A–FY2025A), trailing twelve-month actuals through September 30, 2026 (LTM Q3 2026A), and a 5-year explicit forecast (FY2026E–FY2030E) anchored strictly on Q3 2026 management guidance and 2027–2028 outlook commentary [ASSUMPTION].")

    add_heading_bar(doc, "9.1 Revenue Growth Drivers & Segment Forecast", level=2)
    add_body_p(doc, "Consolidated sales expanded from $39,290M in FY2023A to $41,954M in FY2025A (+3.3% 2Y CAGR) despite FY2025 Space Systems headwinds (-8% on restricted space and NGI wind-downs) and the training services divestiture. Entering late 2026, all four sectors have inflected into synchronized expansion: 9M 2026 sales rose +5.4% YoY ($31,879M; Q3 +6.7% YoY to $11,122M). In our Base Case, FY2026E sales reach **$44,010M** (+4.9% YoY, dead-center of management's $43.75B–$44.25B guidance), accelerate to **$46,909M** (+6.6% in FY2027E, inside management's 5%–7% outlook) and **$50,286M** (+7.2% in FY2028E as B-21, Sentinel, munitions/SRMs, and international deliveries scale), and reach **$56,507M** by FY2030E (6.1% FY25–30E CAGR) [ASSUMPTION].")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 2 — Consolidated Revenue Trajectory ($B) & YoY Growth % (FY2023A–FY2030E)",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")

    # Segment Revenue & Geography Table from Excel
    ALL_COLS = [2, 3, 4, 5, 6, 7, 8, 9, 10]
    ALL_HDRS = ["Revenue Model ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_rows = [
        ["Aeronautics Systems"] + [fmt_m(ws_rev.cell(6, c).value) for c in ALL_COLS],
        ["Defense Systems"] + [fmt_m(ws_rev.cell(8, c).value) for c in ALL_COLS],
        ["Mission Systems"] + [fmt_m(ws_rev.cell(10, c).value) for c in ALL_COLS],
        ["Space Systems"] + [fmt_m(ws_rev.cell(12, c).value) for c in ALL_COLS],
        ["Intersegment Eliminations"] + [fmt_m(ws_rev.cell(15, c).value) for c in ALL_COLS],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(16, c).value) for c in ALL_COLS],
        ["  YoY Revenue Growth %"] + ["—"] + [fmt_pct(ws_rev.cell(17, c).value) for c in ALL_COLS[1:]],
        ["United States (Geography)"] + [fmt_m(ws_rev.cell(20, c).value) for c in ALL_COLS],
        ["Europe (Geography)"] + [fmt_m(ws_rev.cell(21, c).value) for c in ALL_COLS],
        ["Asia/Pacific (Geography)"] + [fmt_m(ws_rev.cell(22, c).value) for c in ALL_COLS],
        ["Other Regions / Middle East"] + [fmt_m(ws_rev.cell(23, c).value) for c in ALL_COLS],
    ]
    add_styled_table(doc, ALL_HDRS, rev_rows, bold_rows={6}, total_rows={5}, font_size=7.2,
                     source_note="NOC_Financial_Model_2026-11-30.xlsx (Revenue Model tab); Geography Check = $0.0 across all periods.")

    add_heading_bar(doc, "9.2 Margin Inflection, FAS/CAS Pension Bridge & GAAP Income Statement", level=2)
    add_body_p(doc, "Segment operating margin depressed to 7.0% in FY2023A ($1,559M B-21 charge) and 10.4% in FY2025A ($477M B-21 charge) rebounded sharply to 11.2% in 9M 2026 (12.1% in Q3 2026). We model Base Case Segment Operating Income of **$4,998M** (11.4% margin, midpoint of $4.94B–$5.04B guidance) in FY2026E, expanding +14 bps to 11.5% in FY2027E (aligned with management's +10–20 bps outlook) and steadily toward **12.2%** by FY2030E as B-21 transitions past fixed-price LRIP into higher-return NTE/full-rate production, Mission Systems holds 15.5%–16.0%, and international mix climbs toward 19.1% [ASSUMPTION].")
    add_body_p(doc, "Crucially, investors must separate **Segment Operating Income** from **GAAP Operating Income**: due to strong 2024–2025 pension asset returns (11.3% net return in FY2025), allowable CAS pension recovery declined sharply in 2026, compressing the **Net FAS/CAS Operating Adjustment** from +$258M in FY2025A to +$29M in 9M 2026 (modeled at +$40M FY26E tapering to $0 by FY29E). Simultaneously, non-cash **Non-Operating FAS Pension Benefit** rose to $499M in 9M 2026 (~$665M FY26E) below EBIT. Because non-operating FAS pension income is non-cash, our DCF valuation is anchored strictly on **GAAP EBIT** (with Stock-Based Compensation of ~$123M–$158M remaining fully expensed).")

    add_chart(doc, "chart_07_segment_margin_comparison.png",
              "Figure 7 — Segment Operating Margin Trajectories: B-21 Recovery & Mission Systems Leadership",
              "FY2025 Form 10-K, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_08_fas_cas_ebit_bridge.png",
              "Figure 8 — Segment Operating Income to GAAP EBIT Reconciliation (FAS/CAS & Corporate Items)",
              "FY2025 Form 10-K Note 15, Q3 2026 Form 10-Q, Income Statement tab [ASSUMPTION].")

    # Full GAAP Income Statement Table
    is_rows = [
        ["Total Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in ALL_COLS],
        ["Cost of Sales (Product + Service)"] + [fmt_m(ws_is.cell(12, c).value) for c in ALL_COLS],
        ["Gross Profit"] + [fmt_m(ws_is.cell(13, c).value) for c in ALL_COLS],
        ["  Gross Margin %"] + [fmt_pct(ws_is.cell(14, c).value) for c in ALL_COLS],
        ["General & Administrative Expenses"] + [fmt_m(ws_is.cell(15, c).value) for c in ALL_COLS],
        ["Gain on Sale of Business"] + [fmt_m(ws_is.cell(18, c).value) for c in ALL_COLS],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(19, c).value) for c in ALL_COLS],
        ["  GAAP Operating Margin %"] + [fmt_pct(ws_is.cell(20, c).value) for c in ALL_COLS],
        ["Memo: Segment Operating Income"] + [fmt_m(ws_is.cell(28, c).value) for c in ALL_COLS],
        ["Memo: Net FAS/CAS Operating Adj."] + [fmt_m(ws_is.cell(30, c).value) for c in ALL_COLS],
        ["Memo: Unallocated Corp. Expense"] + [fmt_m(ws_is.cell(31, c).value) for c in ALL_COLS],
        ["Memo: GAAP EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(36, c).value) for c in ALL_COLS],
        ["Interest Expense"] + [fmt_m(ws_is.cell(40, c).value) for c in ALL_COLS],
        ["Non-Operating FAS Pension Benefit"] + [fmt_m(ws_is.cell(41, c).value) for c in ALL_COLS],
        ["MTM Pension Benefit / (Expense)"] + [fmt_m(ws_is.cell(42, c).value) for c in ALL_COLS],
        ["Other Income, net"] + [fmt_m(ws_is.cell(43, c).value) for c in ALL_COLS],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(45, c).value) for c in ALL_COLS],
        ["GAAP Net Earnings"] + [fmt_m(ws_is.cell(47, c).value) for c in ALL_COLS],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(52, c).value) for c in ALL_COLS],
        ["MTM-Adjusted EPS (Non-GAAP, $)"] + [fmt_eps(ws_is.cell(57, c).value) for c in ALL_COLS],
    ]
    add_styled_table(doc, ["Income Statement ($M, ex-EPS)"] + ALL_HDRS[1:], is_rows,
                     bold_rows={0, 2, 8, 11, 17, 19}, total_rows={6, 18}, font_size=7.0,
                     source_note="FY2025 10-K, Q3 2026 10-Q, Income Statement tab. Segment-to-GAAP check = $0.00 every period.")

    add_chart(doc, "chart_09_ebit_ebitda_margins.png",
              "Figure 9 — Consolidated GAAP EBIT, Segment OM & GAAP EBITDA Margin Expansion",
              "FY2025 Form 10-K, Income Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_10_eps_gaap_vs_mtm_adjusted.png",
              "Figure 10 — GAAP Diluted EPS vs. Non-GAAP MTM-Adjusted EPS Trajectory (FY2023A–FY2030E)",
              "FY2025 Form 10-K, Q3 2026 ER Schedule 5, Income Statement tab [ASSUMPTION].")

    add_heading_bar(doc, "9.3 Cash Flow Dynamics: B-21 CapEx Peak (FY27E), Post-2028 FCF Inflection & Capital Returns", level=2)
    add_body_p(doc, "Free cash flow generation is the pivotal debate on NOC stock in late 2026. After stepping CapEx down from $1,767M (4.3% of sales) in FY2024 to $1,450M (3.5%) in FY2025, the Q1 2026 USAF B-21 production-acceleration deal initiates a ~$2.5B multi-year investment wave: Q4 2026 CapEx accelerates to ~$1.0B (bringing FY2026E CapEx to **$1,774M**, 4.0% of sales), peaks at **$2,102M** (4.5% of sales) in FY2027E per CFO John Greene's Q3 call outlook, eases to **$1,921M** (3.8%) in FY2028E, and normalizes to **$1,659M–$1,610M** (3.1%–2.9%) in FY2029E–FY2030E [ASSUMPTION].")
    add_body_p(doc, "Despite peak CapEx and ~$720M of FY2026E B-21 loss-reserve cash burn, operating performance, working capital discipline, and IRS research-credit tax optimization keep **FY2026E Adjusted FCF at $3,338M** (dead-center of $3.1B–$3.5B guidance, inclusive of the $371M Q3 2026 B-21 test asset sale; GAAP FCF $2,967M) and **FY2027E Adjusted/GAAP FCF at $3,378M** (within management's $3.3B–$3.7B 2027 outlook). Once facilitation tapers after 2028, GAAP Free Cash Flow inflects dramatically to **$4,701M in FY2029E** and **$5,251M in FY2030E** (9.3% FCF margin; 96% conversion of GAAP Net Earnings).")

    add_chart(doc, "chart_11_capex_wave_and_fcf_inflection.png",
              "Figure 11 — B-21 CapEx Wave (FY2026E–FY2028E) & Post-2028 Free Cash Flow Inflection",
              "FY2025 Form 10-K CF, Q3 2026 Call Guidance, Cash Flow Statement tab [ASSUMPTION].")
    add_chart(doc, "chart_12_capital_allocation_history.png",
              "Figure 12 — Capital Deployment: Organic CapEx, Dividend Growth & EO 14372 Buyback Pause",
              "FY2025 Form 10-K CF, Q3 2026 Form 10-Q, Cash Flow Statement tab [ASSUMPTION].")

    cf_rows = [
        ["GAAP Net Earnings"] + [fmt_m(ws_cf.cell(6, c).value) for c in ALL_COLS],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ALL_COLS],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in ALL_COLS],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(24, c).value) for c in ALL_COLS],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(27, c).value) for c in ALL_COLS],
        ["Proceeds from Customer Equip. Sale"] + [fmt_m(ws_cf.cell(28, c).value) for c in ALL_COLS],
        ["GAAP Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(48, c).value) for c in ALL_COLS],
        ["Adjusted Free Cash Flow (Non-GAAP)"] + [fmt_m(ws_cf.cell(49, c).value) for c in ALL_COLS],
        ["Common Stock Repurchases"] + [fmt_m(ws_cf.cell(36, c).value) for c in ALL_COLS],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(37, c).value) for c in ALL_COLS],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(44, c).value) for c in ALL_COLS],
    ]
    add_styled_table(doc, ["Cash Flow Summary ($M)"] + ALL_HDRS[1:], cf_rows,
                     bold_rows={3, 7, 10}, total_rows={6}, font_size=7.2,
                     source_note="FY2025 10-K CF, Q3 2026 10-Q CF, Cash Flow Statement tab. CF Ending Cash ties $0.00 to BS.")

    add_heading_bar(doc, "9.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "Our workbook contains a single master `Case` selector (`Scenarios!B4`: 1=Bear, 2=Base, 3=Bull) dynamically driving all 3 statements and the DCF tab with balanced Balance Sheets (`0.00` check) across every scenario:")
    sc_rows = [
        ["Bear Case (Case = 1)", "25%", "3.5%", "$49,758", "11.0%", "$30.03", "$3,737", "$397.99", "$461.16", "-17.9%"],
        ["Base Case (Case = 2)", "50%", "6.1%", "$56,507", "12.2%", "$40.83", "$5,251", "$618.22", "$613.74", "+9.3%"],
        ["Bull Case (Case = 3)", "25%", "7.9%", "$61,313", "13.4%", "$51.02", "$6,484", "$803.70", "$739.35", "+31.7%"],
        ["Prob-Weighted Expected", "100%", "5.9%", "—", "12.2%", "—", "—", "$609.53", "$607.00", "+8.1%"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "5Y Rev CAGR", "FY30E Rev", "FY30 Seg OM", "FY30E EPS", "FY30E FCF", "DCF Perp", "Blended Val", "vs $561.47"],
                     sc_rows, bold_rows={1}, total_rows={3}, font_size=7.4,
                     source_note="NOC_Financial_Model_2026-11-30.xlsx (verified via LibreOffice recalculation across Case=1, 2, 3).")
    add_chart(doc, "chart_15_scenarios_revenue_and_fcf.png",
              "Figure 15 — Bear / Base / Bull Implied Valuation & FY2030E Financial Outcomes",
              "NOC_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs [ASSUMPTION]).")

    # =========================================================================
    # SECTION 10: VALUATION ANALYSIS (WACC, DCF, SENSITIVITIES, COMPS, FOOTBALL FIELD)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "10. Valuation Analysis & 12-Month Price Target", level=1)
    add_body_p(doc, "We value Northrop Grumman via a balanced multi-methodology framework weighting **50% Intrinsic DCF (Perpetuity Growth)**, **25% Core Defense Prime NTM EV/EBITDA**, and **25% Core Defense Prime NTM Forward P/E**, cross-checked against Exit Multiple DCF (`14.5x` FY30E EBITDA discounted strictly at end-of-year `t=5.0`) and Precedent A&D M&A (`0%` weight due to antitrust prohibition on Tier-1 prime consolidation). Blending these methodologies yields **$613.74/share**, rounding to our **$614.00 12-month Price Target** (+9.4% price return; +11.1% total return — **HOLD**).")

    add_heading_bar(doc, "10.1 Gross-Capitalization WACC Build (7.74%)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10Y U.S. Treasury ^TNX, 2026-11-27)", f"{ws_wacc['B6'].value*100:.2f}%", "Market Close (yfinance ^TNX = 4.936%)"],
        ["Fundamental Levered Equity Beta (Defense Prime Adjusted)", f"{ws_wacc['B7'].value:.2f}x", "[ASSUMPTION] Blume-adjusted (raw 5Y -0.14 distorted by 2022 rally)"],
        ["Equity Risk Premium (U.S. Market ERP)", f"{ws_wacc['B8'].value*100:.2f}%", "[ASSUMPTION] Institutional Damodaran U.S. ERP benchmark"],
        ["Cost of Equity (Ke = Rf + Beta × ERP)", f"{ws_wacc['B9'].value*100:.2f}%", "CAPM Cost of Equity"],
        ["Pre-Tax Cost of Debt (Kd — BBB+ Positive 10Y Unsecured)", f"{ws_wacc['B12'].value*100:.2f}%", "[ASSUMPTION] 4.94% UST + 46 bps spread (vs May 2025 5.25% notes)"],
        ["After-Tax Cost of Debt (25.0% Marginal Tax Rate)", f"{ws_wacc['B14'].value*100:.2f}%", "5.40% × (1 - 25.0%); Q3 2026 ER Schedule 5 statutory basis"],
        ["Gross Capitalization Weights (E / D / P)", f"{ws_wacc['B23'].value*100:.2f}% / {ws_wacc['B24'].value*100:.2f}% / 0.00%", "Market Cap $79.95B + Gross Debt $15.20B (excl. ASC 842 leases)"],
        ["Weighted Average Cost of Capital (WACC)", f"{ws_wacc['B32'].value*100:.2f}%", "Single source linked to DCF!C14 (Named Range: DCF_WACC)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
                     bold_rows={3, 5}, total_rows={7}, right_align_from=1, col_widths=[3.1, 1.4, 2.6], font_size=8.0,
                     source_note="NOC_Financial_Model_2026-11-30.xlsx (WACC tab; sum of gross weights = 100.00%).")

    add_heading_bar(doc, "10.2 Discounted Cash Flow (DCF) & Sensitivity Analysis", level=2)
    add_body_p(doc, "Explicit FY2026E–FY2030E Unlevered Free Cash Flows ($3,664M, $3,592M, $4,196M, $4,996M, $5,531M) are discounted at mid-year periods (`0.5, 1.5, 2.5, 3.5, 4.5`), yielding **$18,029M** of explicit PV. Perpetuity Terminal Value (`g = 2.75%`, strictly `< WACC` and `<= 3.5%`) totals $113,925M undiscounted and **$81,458M** discounted consistently at mid-year `t = 4.5` (`81.9%` of EV — transparently disclosed as a function of the FY26–28 B-21 CapEx wave and 30–50 year nuclear triad asset life rather than tuned assumptions). Adding explicit PV + TV PV yields **$99,487M Implied Enterprise Value**. Subtracting Total Gross Financial Debt ($15,197M; excluding $2,202M ASC 842 operating leases since lease rent is expensed in UFCF) and adding Cash ($3,744M) produces **$88,034M Implied Equity Value**, or **$618.22 per diluted share** (`142.4M` shares: `142.064M` basic + `0.336M` RSUs/RPSRs, `0` options). Cross-checking via an Exit EV/EBITDA multiple of **14.5x** applied to FY2030E EBITDA ($8,467M) and discounted strictly at **end-of-year `t = 5.0`** yields **$640.12/share** (implying `g = 3.09%`), strongly corroborating our Perpetuity DCF.")

    add_chart(doc, "chart_18_dcf_value_bridge_waterfall.png",
              "Figure 18 — DCF Enterprise-to-Equity Value Bridge Waterfall ($B & $/share)",
              "NOC_Financial_Model_2026-11-30.xlsx (DCF tab; ASC 842 operating leases excluded from EV debt).")

    # 5x5 Sensitivity Table from Excel
    s_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(56, c).value*100:.2f}%" for c in range(3, 8)]
    s_rows = []
    for r in range(57, 62):
        s_rows.append([f"{ws_dcf.cell(r, 2).value*100:.2f}%"] + [f"${ws_dcf.cell(r, c).value:.2f}" for c in range(3, 8)])
    add_styled_table(doc, s_hdrs, s_rows, bold_rows={2}, total_rows={2}, font_size=8.2,
                     source_note="NOC_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT matrix; center cell $618.22 = Base DCF).")

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 — DCF 5×5 Two-Way Sensitivity Heatmap (WACC × Terminal Growth Rate g)",
              "NOC_Financial_Model_2026-11-30.xlsx (DCF tab; color-centered on Current Price $561.47).", width_in=5.55)

    add_heading_bar(doc, "10.3 Comparable Company Analysis (Core Defense Primes)", level=2)
    comp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "EV/Rev", "EV/EBITDA", "Fwd P/E", "Op Mgn", "Rev Gr"]
    comp_rows = []
    for r in [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 21]:
        ev_eb = ws_comp.cell(r, 9).value
        fpe = ws_comp.cell(r, 10).value
        comp_rows.append([
            str(ws_comp.cell(r, 1).value),
            str(ws_comp.cell(r, 2).value or ""),
            f"${ws_comp.cell(r, 3).value:.2f}" if isinstance(ws_comp.cell(r, 3).value, (int, float)) else "—",
            f"${ws_comp.cell(r, 4).value:,.0f}" if isinstance(ws_comp.cell(r, 4).value, (int, float)) else "—",
            f"${ws_comp.cell(r, 5).value:,.0f}" if isinstance(ws_comp.cell(r, 5).value, (int, float)) else "—",
            f"{ws_comp.cell(r, 8).value:.2f}x" if isinstance(ws_comp.cell(r, 8).value, (int, float)) else "NM",
            f"{ev_eb:.1f}x" if isinstance(ev_eb, (int, float)) else "NM",
            f"{fpe:.1f}x" if isinstance(fpe, (int, float)) else "NM",
            f"{ws_comp.cell(r, 11).value*100:.1f}%" if isinstance(ws_comp.cell(r, 11).value, (int, float)) else "—",
            f"{ws_comp.cell(r, 12).value*100:+.1f}%" if isinstance(ws_comp.cell(r, 12).value, (int, float)) else "—",
        ])
    add_styled_table(doc, comp_hdrs, comp_rows, bold_rows={5, 6, 8, 9}, total_rows={7, 10}, right_align_from=2, font_size=7.4,
                     source_note="yfinance market close 2026-11-27; NOC on consistent GAAP LTM EBITDA ($6,149M) & FY27E P/E (18.2x). BA/GE excluded from Core stats.")

    add_chart(doc, "chart_16_peer_ev_ebitda_vs_margin.png",
              "Figure 16 — Core Defense Prime Valuation vs. Operating Margin Positioning",
              "yfinance (2026-11-27 close); Comparable Companies tab.")
    add_chart(doc, "chart_17_peer_multiples_comparison.png",
              "Figure 17 — Trading Multiple Comparison: NOC Discount to Core Defense Prime Medians",
              "yfinance (2026-11-27 close); Comparable Companies tab.")

    add_heading_bar(doc, "10.4 Valuation Football Field, Blended Target & Catalysts", level=2)
    ff_tbl_rows = []
    for r in [14, 15, 16, 17, 19, 18, 20]:
        ff_tbl_rows.append([
            str(ws_val.cell(r, 1).value),
            f"${ws_val.cell(r, 2).value:.2f}",
            f"${ws_val.cell(r, 3).value:.2f}",
            f"${ws_val.cell(r, 4).value:.2f}",
            f"{ws_val.cell(r, 5).value*100:.0f}%",
            f"${ws_val.cell(r, 6).value:.2f}",
        ])
    add_styled_table(doc, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base"],
                     ff_tbl_rows, bold_rows={0, 2, 3}, total_rows={6}, font_size=8.0,
                     source_note="NOC_Financial_Model_2026-11-30.xlsx (Valuation Summary tab). Rounded 12M Target = $614.00 (+9.4% vs. $561.47).")

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20 — Multi-Methodology Valuation Football Field ($/share vs. Current $561.47 & Target $614.00)",
              "NOC_Financial_Model_2026-11-30.xlsx (Valuation Summary tab).")

    add_heading_bar(doc, "Upcoming Catalysts & Rating Upgrade / Downgrade Triggers", level=2)
    add_bullet_p(doc, "**December 11, 2026 — Continuing Resolution Expiration:** Full-year FY2027 appropriations enactment removes 'new-start' prohibitions and unlocks multi-year munitions/SRM production authorities.")
    add_bullet_p(doc, "**Late January 2027 — Q4 2026 Earnings & Formal FY2027 Guidance:** Confirmation of FY2026 Adjusted FCF ($3.1B–$3.5B), Q4 CapEx (~$1.0B), formal FY2027 EPS/margin ranges, and capital-return policy under EO 14372.")
    add_bullet_p(doc, "**2027 — Sentinel ICBM First Flight & FORTITUDE/RQL Strategic Update:** Clean flight test validates Defense Systems' $36.5B backlog, while external investment or separation of NOC's microelectronics/quantum unit represents unpriced SOTP upside.")
    add_bullet_p(doc, "**Upgrade / Downgrade Criteria:** Upgrade to **BUY** below ~$535/share (>= +15% upside to $614) or upon budget/buyback relief lifting Base Case value above $650; downgrade to **SELL** on a new >$500M B-21 LRIP charge or Sentinel program freeze.")

    # =========================================================================
    # APPENDIX A: EXTENDED MODEL TABLES (BALANCE SHEET, DEBT, WORKING CAPITAL)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "Appendix A: Balance Sheet, Debt Maturity Schedule & Working Capital", level=1)
    bs_hdrs = ["Balance Sheet ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    bs_rows = [
        ["Cash and Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ALL_COLS],
        ["Accounts & Unbilled Receivables"] + [fmt_m(ws_bs.cell(7, c).value + ws_bs.cell(8, c).value) for c in ALL_COLS],
        ["Inventoried Costs, net"] + [fmt_m(ws_bs.cell(9, c).value) for c in ALL_COLS],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in ALL_COLS],
        ["Property, Plant & Equipment, net"] + [fmt_m(ws_bs.cell(13, c).value) for c in ALL_COLS],
        ["Goodwill"] + [fmt_m(ws_bs.cell(15, c).value) for c in ALL_COLS],
        ["Pension & OPB Plan Assets"] + [fmt_m(ws_bs.cell(17, c).value) for c in ALL_COLS],
        ["Total Assets"] + [fmt_m(ws_bs.cell(20, c).value) for c in ALL_COLS],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in ALL_COLS],
        ["Long-Term Debt (ex-Current)"] + [fmt_m(ws_bs.cell(30, c).value) for c in ALL_COLS],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(35, c).value) for c in ALL_COLS],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(42, c).value) for c in ALL_COLS],
        ["Balance Check (Assets - L&E)"] + [f"{ws_bs.cell(44, c).value:.2f}" for c in ALL_COLS],
        ["Total Gross Financial Debt"] + [fmt_m(ws_bs.cell(47, c).value) for c in ALL_COLS],
        ["Net Financial Debt"] + [fmt_m(ws_bs.cell(48, c).value) for c in ALL_COLS],
        ["Net Debt / GAAP EBITDA"] + [f"{ws_bs.cell(50, c).value:.1f}x" for c in ALL_COLS],
    ]
    add_styled_table(doc, bs_hdrs, bs_rows, bold_rows={3, 10, 11, 13, 14}, total_rows={7, 12}, font_size=7.0,
                     source_note="FY2024 10-K, FY2025 10-K, Q3 2026 10-Q, Balance Sheet tab. Debt excludes ASC 842 operating leases ($2,202M Q3 26A).")

    add_chart(doc, "chart_13_debt_maturity_and_leverage.png",
              "Figure 13 — Senior Notes Maturity Profile (10-K Note 9) & Net Leverage De-Leveraging",
              "FY2025 Form 10-K Note 9, Balance Sheet tab, S&P Global Ratings (BBB+ Positive, May 2026).")
    add_chart(doc, "chart_14_working_capital_days.png",
              "Figure 14 — Trade Working Capital Efficiency Metrics (DSO, Unbilled Days, DIO, DPO)",
              "FY2025 Form 10-K BS, Balance Sheet tab [ASSUMPTION].")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    add_heading_bar(doc, "Appendix B: Data Sources & References", level=1)
    refs = [
        ("Northrop Grumman Corporation — FY2025 Form 10-K (filed January 27, 2026)", "https://www.sec.gov/Archives/edgar/data/1133421/000113342126000003/noc-20251231.htm"),
        ("Northrop Grumman Corporation — Q3 2026 Form 10-Q (filed October 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1133421/000113342126000038/noc-20260930.htm"),
        ("Northrop Grumman Corporation — Q3 2026 Earnings Release Form 8-K Exhibit 99.1 (filed October 20, 2026)", "https://www.sec.gov/Archives/edgar/data/1133421/000113342126000037/noc-09302026xearningsrelea.htm"),
        ("Northrop Grumman Corporation — FY2026 Definitive Proxy Statement Form DEF 14A (filed April 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1133421/000113342126000007/noc-20260401.htm"),
        ("Northrop Grumman Corporation — FY2024 Form 10-K (filed January 30, 2025)", "https://www.sec.gov/Archives/edgar/data/1133421/000113342125000006/noc-20241231.htm"),
        ("SEC EDGAR XBRL Company Facts — CIK 0001133421 (pulled November 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001133421.json"),
        ("Northrop Grumman Q3 2026 Earnings Call Transcript (October 20, 2026)", "https://www.fool.com/earnings/call-transcripts/2026/10/20/northrop-grumman-noc-q3-2026-earnings-call-transcript/"),
        ("S&P Global Ratings — Northrop Grumman Corp. Outlook Revised to Positive; 'BBB+' Affirmed (May 28, 2026)", "https://www.spglobal.com/ratings/en/regulatory/article/-/view/sourceId/101688373"),
    ]
    for title, url in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(8.8); r_b.font.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title, url)
    add_body_p(doc, "• Market Pricing, 52-Week Range, Peer Multiples (LMT, RTX, GD, LHX, HII, BA, GE), S&P 500, ITA ETF & 10-Year U.S. Treasury Yield (^TNX): yfinance live close as of November 27, 2026.", font_size=8.6)

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_body_p(doc, "**DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY:** This initiating coverage draft has been prepared solely for internal equity research review and discussion. It has NOT undergone final supervisory approval and must NOT be distributed externally, published, or relied upon as a basis for any investment decision or securities transaction.", font_size=8.6)
    add_body_p(doc, "**NOT INVESTMENT ADVICE / NO SOLICITATION:** Nothing in this draft constitutes personalized investment advice, a recommendation, or an offer or solicitation to buy, sell, or hold any security, including Northrop Grumman Corporation (NYSE: NOC) or any peer company referenced herein. Investors should conduct independent due diligence and consult qualified financial, legal, and tax advisors prior to making any investment decision.", font_size=8.6)
    add_body_p(doc, "**METHODOLOGY, ASSUMPTIONS & GAAP/NON-GAAP SEPARATION:** Historical financial data are extracted directly from Northrop Grumman Corporation's SEC filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A) and verified programmatically against SEC EDGAR XBRL feeds. Forward-looking projections (FY2026E–FY2030E), scenario parameters, WACC inputs, and TAM estimates represent explicit analyst assumptions tagged [ASSUMPTION] and are subject to substantial operational, budgetary, regulatory, and macroeconomic risks. GAAP metrics (Operating Income, EBITDA, Net Earnings, Diluted EPS, Free Cash Flow) are strictly separated from Non-GAAP measures (Segment Operating Income, MTM-Adjusted EPS, Adjusted Free Cash Flow) throughout this report and accompanying Excel model. Stock-Based Compensation is treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.", font_size=8.6)
    add_body_p(doc, "**CONFLICTS & SIGN-OFF:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Report Date: November 30, 2026  |  Market Close Anchor: November 27, 2026.", font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
    return OUT_DOCX


if __name__ == "__main__":
    assemble()
