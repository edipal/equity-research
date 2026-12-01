#!/usr/bin/env python3
"""
Task 5 Programmatic Institutional Initiation Report Assembler for Constellation Brands, Inc. (NYSE: STZ).
Builds research/companies/STZ/reports/STZ_Initiation_Report_2026-11-30.docx directly from:
  - Task 1: STZ_Research_Document_2026-11-30.md (cleanly parsed into native Word styles, zero raw markdown)
  - Task 2 & 3: STZ_Financial_Model_2026-11-30.xlsx (data_only=True cached values from LibreOffice recalc)
  - Task 3: STZ_Valuation_Analysis_2026-11-30.md
  - Task 4: All 22 300 DPI PNG charts in reports/charts/ (<= 6.0" width)
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
STZ_DIR = REPO_ROOT / "research" / "companies" / "STZ"
MODEL_PATH = STZ_DIR / "models" / "STZ_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = STZ_DIR / "reports" / "STZ_Research_Document_2026-11-30.md"
VALUATION_MD = STZ_DIR / "reports" / "STZ_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = STZ_DIR / "reports" / "charts"
OUT_DOCX = STZ_DIR / "reports" / "STZ_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ALT_HEX = "F7F9FC"
RED_HEX = "C00000"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x22, 0x22, 0x22)
RGB_MUTED = RGBColor(0x59, 0x59, 0x59)
RGB_RED = RGBColor(0xC0, 0x00, 0x00)
RGB_GREEN = RGBColor(0x1F, 0x6B, 0x2A)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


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
    r_fonts.set(qn("w:ascii"), "Calibri"); r_fonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.extend([r_fonts, sz, color, u])
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_rich_runs(p, text: str, size: float = 9.5, base_color=RGB_DARK, base_italic: bool = False) -> None:
    """Parse inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly with zero raw tokens left."""
    # Clean any stray backticks first while preserving text
    text = text.replace("`", "")
    # Tokenize links, bold, italic
    token_re = re.compile(r"(\[[^\]]+\]\(https?://[^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"; r.font.size = Pt(size); r.font.color.rgb = base_color; r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(p, lbl, url)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"; r.font.size = Pt(size); r.bold = True; r.font.color.rgb = base_color; r.italic = base_italic
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"; r.font.size = Pt(size); r.italic = True; r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"; r.font.size = Pt(size); r.font.color.rgb = base_color; r.italic = base_italic


def add_heading_1(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(13.5); r.bold = True; r.font.color.rgb = RGB_NAVY
    # Mark outline level 1 for TOC
    outline = OxmlElement("w:outlineLvl"); outline.set(qn("w:val"), "0")
    pPr.append(outline)


def add_heading_2(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    outline = OxmlElement("w:outlineLvl"); outline.set(qn("w:val"), "1")
    pPr.append(outline)
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(11); r.bold = True; r.font.color.rgb = RGB_NAVY


def add_heading_3(doc: Document, title: str) -> None:
    title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"; r.font.size = Pt(10); r.bold = True; r.font.color.rgb = RGB_DARK


def add_body(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, size=size)


def add_bullet(doc: Document, text: str, prefix: str = "■ ", size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rp = p.add_run(prefix)
    rp.font.name = "Calibri"; rp.font.size = Pt(size); rp.bold = True; rp.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    rc = cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.bold = True; rc.font.color.rgb = RGB_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.italic = True; rs.font.color.rgb = RGB_MUTED


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    title: str | None = None,
    source: str | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.bold = True; rt.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for c_idx, h in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = True; r.font.color.rgb = RGB_WHITE

    for r_idx, rdata in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        r_trPr = row_obj._tr.get_or_add_trPr()
        r_trPr.append(OxmlElement("w:cantSplit"))
        is_hl = r_idx in highlight_rows
        is_b = r_idx in bold_rows or is_hl
        bg = TOTAL_HEX if is_hl else (ALT_HEX if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(rdata):
            cell = row_obj.cells[c_idx]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.bold = is_b; r.font.color.rgb = RGB_DARK

    if col_widths:
        for row_obj in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row_obj.cells[c_idx].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        rs = sp.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.italic = True; rs.font.color.rgb = RGB_MUTED


def render_markdown_section(doc: Document, md_lines: list[str], inject_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullet lists, and tables into native Word elements."""
    inject_charts = inject_charts or {}
    i = 0
    n = len(md_lines)
    while i < n:
        ln = md_lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("#### "):
            add_heading_3(doc, ln[5:].strip())
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_heading_2(doc, title)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            add_heading_1(doc, title)
            if title in inject_charts:
                fname, cap, src = inject_charts[title]
                add_chart(doc, fname, cap, src)
            i += 1
            continue
        # Markdown Table
        if ln.startswith("|") and i + 1 < n and md_lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            while i < n and md_lines[i].strip().startswith("|"):
                raw_r = md_lines[i].strip()
                cells = [c.strip() for c in raw_r.strip("|").split("|")]
                if any("**" in c for c in cells):
                    brows.add(len(trows))
                trows.append(cells)
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=brows, font_size=8.0)
            continue
        # Bulleted or numbered items
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            if ln.startswith("- "):
                add_bullet(doc, ln[2:].strip(), prefix="■ ")
            else:
                m = re.match(r"^(\d+\.\s+)(.*)", ln)
                add_bullet(doc, m.group(2).strip(), prefix=m.group(1))
            i += 1
            continue
        # Italic note paragraph
        if ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(4)
            add_rich_runs(p, ln[1:-1], size=8.3, base_color=RGB_MUTED, base_italic=True)
            i += 1
            continue
        # Standard paragraph
        add_body(doc, ln)
        i += 1


def extract_md_sections(md_path: Path) -> dict[str, list[str]]:
    lines = md_path.read_text(encoding="utf-8").splitlines()
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for ln in lines:
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def fmt_m(v: float | None) -> str:
    if v is None: return "—"
    return f"${v:,.1f}" if v >= 0 else f"(${abs(v):,.1f})"


def fmt_pct(v: float | None, dec: int = 1) -> str:
    if v is None: return "—"
    return f"{v*100:.{dec}f}%"


def fmt_eps(v: float | None) -> str:
    if v is None: return "—"
    return f"${v:.2f}" if v >= 0 else f"(${abs(v):.2f})"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    doc = Document()
    # Configure dense institutional page layout (0.65" margins -> 7.2" usable width, charts <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Constellation Brands, Inc. (NYSE: STZ)  |  INITIATING COVERAGE — BUY ($188.00 PT)  |  DRAFT (2026-11-30)")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = RGB_MUTED

        # Running Footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)          Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = RGB_MUTED
        add_field(fp.add_run(), "NUMPAGES")
        for r in fp.runs:
            r.font.name = "Calibri"; r.font.size = Pt(8.0); r.font.color.rgb = RGB_MUTED

        # Page 1 Footer
        f1 = sec.first_page_footer.paragraphs[0]
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_f1 = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: November 30, 2026 (Market Close: November 27, 2026)")
        r_f1.font.name = "Calibri"; r_f1.font.size = Pt(7.8); r_f1.bold = True; r_f1.font.color.rgb = RGB_RED

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_cell = b_tbl.rows[0].cells[0]
    shade_cell(b_cell, RED_HEX)
    set_cell_margins(b_cell, top=30, bottom=30, left=70, right=70)
    bp = b_cell.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"; br.font.size = Pt(8.5); br.bold = True; br.font.color.rgb = RGB_WHITE

    # Main Initiating Coverage Masthead
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(m_tbl)
    c_l, c_r = m_tbl.rows[0].cells
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=60, bottom=60, left=90, right=60)
    set_cell_margins(c_r, top=60, bottom=60, left=60, right=90)
    c_l.width = Inches(4.7); c_r.width = Inches(2.5)
    pl = c_l.paragraphs[0]; pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(1)
    rl1 = pl.add_run("INITIATING COVERAGE\n"); rl1.font.name = "Calibri"; rl1.font.size = Pt(9.5); rl1.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("Constellation Brands, Inc. (NYSE: STZ)"); rl2.font.name = "Calibri"; rl2.font.size = Pt(15); rl2.bold = True; rl2.font.color.rgb = RGB_WHITE
    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT; pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("November 30, 2026\n"); rr1.font.name = "Calibri"; rr1.font.size = Pt(10.5); rr1.bold = True; rr1.font.color.rgb = RGB_WHITE
    rr2 = pr.add_run("Consumer Staples / Beverage Alcohol\nMarket Close: November 27, 2026"); rr2.font.name = "Calibri"; rr2.font.size = Pt(8.2); rr2.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Price Performance
    grid = doc.add_table(rows=1, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    grid.autofit = False
    remove_table_borders(grid)
    # Lock exact XML tblGrid & tblLayout so LibreOffice honors 2.90" / 4.30" split (7.20" total)
    tblPr = grid._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(7.20*1440)}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblGrid = grid._tbl.tblGrid
    for gc in list(tblGrid):
        tblGrid.remove(gc)
    for col_in in (2.90, 4.30):
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(col_in * 1440)))
        tblGrid.append(gc)

    g_l, g_r = grid.rows[0].cells
    for cell_obj, col_in in ((g_l, 2.90), (g_r, 4.30)):
        cell_obj.width = Inches(col_in)
        tcPr = cell_obj._tc.get_or_add_tcPr()
        for old_w in tcPr.findall(qn("w:tcW")):
            tcPr.remove(old_w)
        tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(col_in*1440)}" w:type="dxa"/>'))
    set_cell_margins(g_l, top=15, bottom=15, left=10, right=50)
    set_cell_margins(g_r, top=15, bottom=15, left=40, right=10)

    # Nested Rating Box inside g_l
    rbox = g_l.add_table(rows=10, cols=2)
    rbox.autofit = False
    set_table_borders(rbox, color="D9E1F2", sz="4")
    rating_rows = [
        ("Rating", "BUY", True),
        ("Price (2026-11-27)", f"${ws_v['B6'].value:.2f}", False),
        ("12M Price Target", f"${ws_v['B8'].value:.2f} (+{ws_v['B9'].value*100:.1f}%)", True),
        ("12M Total Return (incl. Div)", f"+{ws_v['B11'].value*100:.1f}%", True),
        ("52-Week Range", "$110.60 – $168.60", False),
        ("Market Cap / Shares", f"${ws_v['E7'].value/1000:.2f}B / {ws_v['E9'].value:.1f}M", False),
        ("Enterprise Value (EV)", f"${ws_v['E8'].value/1000:.2f}B", False),
        ("Bear / Base / Bull", "$126 / $188 / $244", False),
        ("Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", False),
        ("Status / Date", "DRAFT | 2026-11-30", False),
    ]
    for idx, (k, v, hl) in enumerate(rating_rows):
        c0, c1 = rbox.rows[idx].cells
        c0.width = Inches(1.30); c1.width = Inches(1.48)
        if hl:
            shade_cell(c0, TOTAL_HEX if idx != 0 else NAVY_HEX)
            shade_cell(c1, TOTAL_HEX if idx != 0 else NAVY_HEX)
        elif idx % 2 == 1:
            shade_cell(c0, ALT_HEX); shade_cell(c1, ALT_HEX)
        set_cell_margins(c0, top=16, bottom=16, left=35, right=20)
        set_cell_margins(c1, top=16, bottom=16, left=20, right=35)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r1 = p1.add_run(v)
        r0.font.name = "Calibri"; r0.font.size = Pt(7.5); r0.bold = (idx in (0, 2, 3))
        r1.font.name = "Calibri"; r1.font.size = Pt(7.4); r1.bold = (idx in (0, 1, 2, 3))
        if idx == 0:
            r0.font.color.rgb = RGB_WHITE; r1.font.color.rgb = RGB_WHITE
        else:
            r0.font.color.rgb = RGB_DARK
            r1.font.color.rgb = RGB_GREEN if idx in (2, 3) else RGB_DARK

    # Figure 1 inside g_r (4.05" inside locked 4.30" column -> zero clipping!)
    p_fig1 = g_r.paragraphs[0]
    p_fig1.paragraph_format.space_before = Pt(0); p_fig1.paragraph_format.space_after = Pt(1)
    r_f1t = p_fig1.add_run("Figure 1 - STZ 24-Month Share Price vs. XLP & S&P 500")
    r_f1t.font.name = "Calibri"; r_f1t.font.size = Pt(8.2); r_f1t.bold = True; r_f1t.font.color.rgb = RGB_NAVY
    p_pic1 = g_r.add_paragraph()
    p_pic1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_pic1.paragraph_format.space_before = Pt(0); p_pic1.paragraph_format.space_after = Pt(1)
    p_pic1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.05))
    p_s1 = g_r.add_paragraph()
    p_s1.paragraph_format.space_before = Pt(0); p_s1.paragraph_format.space_after = Pt(0)
    rs1 = p_s1.add_run("Source: Yahoo Finance daily close ($140.98 as of 2026-11-27); 12M Price Target: $188.00.")
    rs1.font.name = "Calibri"; rs1.font.size = Pt(7.0); rs1.italic = True; rs1.font.color.rgb = RGB_MUTED

    # Page 1 Thesis Headline Bar
    bar_t = doc.add_table(rows=1, cols=1)
    bar_t.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar_t.rows[0].cells[0]
    shade_cell(bc, SUBHDR_HEX)
    set_cell_margins(bc, top=26, bottom=26, left=65, right=65)
    bp2 = bc.paragraphs[0]; bp2.paragraph_format.space_before = Pt(0); bp2.paragraph_format.space_after = Pt(0)
    br2 = bp2.add_run("INITIATING COVERAGE — Rating: BUY | Current Price: $140.98 | 12M Target: $188.00 (+33.4%) | VERACRUZ FCF INFLECTION")
    br2.font.name = "Calibri"; br2.font.size = Pt(8.3); br2.bold = True; br2.font.color.rgb = RGB_NAVY

    # Page 1 Four Quantified Bullets (compact density so entire bottom summary table fits cleanly on Page 1)
    p1_bullets = [
        "**Initiating Coverage at BUY with a $188.00 12M Price Target (+33.4% Price Upside; +36.3% Total Return).** Following a sharp de-rating from >$260 to $140.98 (close 2026-11-27), STZ trades at 10.1x LTM EV/Comparable EBITDA and 11.9x FY27E Comparable P/E ($11.81E) — a deep discount to the 9-peer Global Beverage Alcohol median (11.1x EV/EBITDA, 14.8x Fwd P/E) and its 10-year avg (~18.1x P/E) despite a sector-best 36.8% LTM Comparable EBITDA margin (+1,340 bps vs. peers).",
        "**Cleaned-Up Pure-Play Beer Engine (>92% of Sales) Stabilizing into Next-Wave Growth.** Post-2025 divestitures of SVEDKA ($409.2M) and mainstream wine to The Wine Group ($845.9M) plus Canopy deconsolidation ($21.2M carrying value), Beer drives 92.2% of LTM sales ($8,492.8M) at 38%–39% EBIT margins. H1 FY27 Beer depletions stabilized to -0.5% (vs. -2.1% FY26) as Pacifico (+19% Q2), Victoria (+15%), and Modelo Chelada (+5%) made STZ the #1 U.S. beer dollar & volume share gainer.",
        "**Post-Veracruz CapEx Step-Down Unlocks a $1.7B to $2.4B Free Cash Flow Inflection [ASSUMPTION].** As Veracruz brewery production starts in mid-FY27 (48M to 55M hl by FY28), CapEx moderates from $1,269.1M (FY24) to $797.6M (FY27E) and ~$538.9M (FY31E), funding $900M–$1,200M/yr buybacks ($2.55B left on $4.0B authorization) plus a $4.12 dividend (2.9% yield) while cutting net leverage from 3.02x to 2.38x.",
        "**Asymmetric ~7:1 Bull/Bear Risk-Reward.** Blended valuation (50% DCF PGR $206.70 @ 6.73% WACC / 1.50% g, 25% DCF Exit $174.04 @ 11.0x, 25% Global Comps $166.45) yields $188.47 ($188.00 rounded), aligned with $184.09 probability-weighted EV across Bear ($126, -10.6%), Base ($188, +33.4%), and Bull ($244, +73.1%). Key risks: U.S.–Mexico tariffs, Hispanic macro softness, GLP-1/Gen-Z moderation, and 11.48M Sands family pledged shares.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, prefix="■ ", size=7.8, space_after=1.8)

    # Page 1 Bottom Summary Financial Table (FY24A - FY28E) — single-line labels & tight padding to stay 100% on Page 1!
    p1_cols = [2, 3, 4, 6, 7]
    p1_hdrs = ["Financial & Valuation Summary ($M, ex. EPS)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E"]
    ev_curr = ws_v["E8"].value
    px_curr = ws_v["B6"].value
    p1_rows = [
        ["Consolidated Net Sales ($M)"] + [fmt_m(ws_is.cell(8, c).value) for c in p1_cols],
        ["  YoY Net Sales Growth (%)"] + ["—" if c == 2 else fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(12, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT, $M)"] + [fmt_m(ws_is.cell(19, c).value) for c in p1_cols],
        ["Comparable EBITDA ($M) [Non-GAAP]"] + [fmt_m(ws_is.cell(42, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(35, c).value) for c in p1_cols],
        ["Comparable Diluted EPS ($) [Non-GAAP]"] + [fmt_eps(ws_is.cell(44, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(33, c).value) for c in p1_cols],
        ["EV / Comparable EBITDA (x)"] + [f"{ev_curr / ws_is.cell(42, c).value:.1f}x" for c in p1_cols],
        ["P / Comparable EPS (x)"] + [f"{px_curr / ws_is.cell(44, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 4, 6, 7}, highlight_rows={6}, font_size=7.3,
        col_widths=[2.45, 0.95, 0.95, 0.95, 0.95, 0.95],
        source="FY24A–FY26A per FY2026 Form 10-K (filed 2026-04-22); FY27E–FY28E per internal draft model [ASSUMPTION]; Multiples at $140.98 close (2026-11-27)."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "Table of Contents")
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_before = Pt(4); toc_p.paragraph_format.space_after = Pt(8)
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Right-click and select 'Update Field' in Word if viewing before LibreOffice PDF rendering. All page references update automatically upon PDF export.", size=8.2)

    toc_guide = [
        ["Page 1", "Initiating Coverage Summary Tearsheet (BUY, $188.00 PT, Figure 1, Key Metrics)"],
        ["Section 1", "Investment Thesis Pillars & Comprehensive Risk Assessment (12 Risks Across 4 Categories)"],
        ["Section 2", "Company Overview (Company 101): Business Model, History, Management, Products, GTM, Industry & Competition"],
        ["Section 3", "Financial Analysis, 5-Year Projection Assumptions & Bear/Base/Bull Scenarios (FY24A–FY31E)"],
        ["Section 4", "Valuation Analysis: Gross-Cap WACC, EOY DCF, Dual 5×5 Sensitivities, Global Comps & Football Field"],
        ["Appendix A", "Extended Financial Statements (Balance Sheet, Cash Flow & GAAP-to-Comparable Reconciliations)"],
        ["Appendix B", "Data Sources & Primary Filing References (Clickable SEC EDGAR & Market Data Links)"],
        ["Appendix C", "Mandatory Disclosures, Draft Status Notice & Analyst Review Sign-Off"],
    ]
    add_styled_table(doc, ["Report Section", "Scope & Contents"], toc_guide, title="Report Structure Overview", font_size=8.5, col_widths=[1.2, 6.0])

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISK ASSESSMENT
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "1. Investment Thesis & Risk Assessment")
    add_heading_2(doc, "1.1 Core Investment Thesis — Four Quantified Pillars")
    add_body(doc, "We initiate coverage of Constellation Brands, Inc. (NYSE: STZ) with a **BUY** rating and a **12-Month Price Target of $188.00** ($188.47 unrounded), implying **+33.4% price upside** and a **+36.3% total return** including STZ's 2.9% forward dividend yield ($4.12 annualized). Over the past 24 months, STZ has suffered an unusually severe multiple compression — falling from above $260 to a 52-week low of $110.60 in October 2026 before stabilizing at $140.98 (market close November 27, 2026) — as investors simultaneously priced in Hispanic consumer macroeconomic weakness, U.S.–Mexico and aluminum tariff uncertainty, GLP-1/Gen-Z alcohol moderation, and multi-year Wine & Spirits impairments. While these headwinds are genuine and must be underwritten conservatively, we believe the market has over-extrapolated cyclical volume deceleration and is mispricing STZ's structurally superior Beer franchise at **10.1x LTM EV/Comparable EBITDA** and **11.9x FY27E Comparable P/E** — a discount to global beverage alcohol peers generating 1,340 bps lower EBITDA margins.")

    pillars = [
        "**Pillar 1 — Stabilizing Beer Depletions Backed by #1 U.S. Share Gains and Next-Wave Growth Engines:** After FY2026 Beer depletions declined 2.1% amid acute Hispanic consumer budget and socioeconomic pressures, H1 FY2027 Beer depletions stabilized dramatically to -0.5% (-0.6% in Q2 FY27), while H1 Beer net sales rose +3.9% YoY to $4,757.1M. Crucially, STZ ranked as the #1 dollar and volume share gainer across the entire U.S. beer category in Circana tracked channels (Q2 FY27 Form 8-K), placing 5 of the top-15 dollar share gainers: Modelo Especial (#1 U.S. beer by dollars; #3 share gainer), Pacifico (+19% Q2 depletions; #2 share gainer; newly top-10 U.S. beer), Victoria (+15%; #10 share gainer), Modelo Chelada (+5%; #6 share gainer), and Corona Familiar (#14). National eastward distribution expansion of Pacifico and Victoria provides a multi-year growth bridge while Modelo Especial laps depressed Hispanic base comparisons.",
        "**Pillar 2 — Unmatched 38%–39% Beer Operating Margin Moat Protected by Mexican Scale and Cost Savings:** STZ's perpetual, exclusive U.S. license and concentrated Mexican brewery footprint (~48M hectoliters scaling to ~55M hl by FY28) generate 38.0%–39.7% Beer comparable EBIT margins — roughly 1,340 bps higher on a consolidated EBITDA basis (36.8%) than the 9-peer Global Beverage Alcohol median (23.4%). Even as management stepped up Beer marketing to 9.5% of net sales in H1 FY27, Beer comparable EBIT margin held at 39.0%, supported by selective +1.5% annual pricing, moderating tariff headwinds, and the 2025 Restructuring Initiative targeting >$200M in net annualized enterprise cost savings by FY2028.",
        "**Pillar 3 — Post-Veracruz CapEx Inflection Driving $1.7B to $2.4B Annual Free Cash Flow and Aggressive Share Shrinkage [ASSUMPTION]:** STZ is exiting a multi-year heavy brewery construction cycle ($1,269.1M CapEx in FY24; $1,214.1M in FY25). With initial production at the modular Veracruz Brewery commencing in mid-FY2027, CapEx dropped to $875.0M in FY26 and is guided to ~$800M in FY27E before moderating toward ~$540M (~5.3% of sales) by FY31E. Consequently, we forecast Levered FCF inflecting from $1,713.0M in FY27E ($1.6B–$1.7B guidance) to $2,361.7M by FY31E (23.2% FCF margin). With $2,546.2M remaining under the April 2025 $4.0B share repurchase authorization (as of Sept 30, 2026), STZ can retire ~$900M–$1,200M of stock annually (~3.5%–4.0% of float/yr at trough multiples), shrinking weighted-average diluted shares from 175.6M in FY26 to ~146.4M by FY31E while reducing net leverage from 3.02x to 2.38x.",
        "**Pillar 4 — Radical Portfolio Clean-Up Under CEO Nicholas Fink Eliminates Historic Conglomerate Drags:** Between January 2025 and Q2 FY2027, STZ systematically exited its chronic underperformers: selling SVEDKA ($409.2M, Jan 2025), divesting six mainstream wine brands to The Wine Group ($845.9M, June 2025), exiting New Zealand wine assets (Q1 FY27), impairing Nelson's Green Brier for divestiture (Q2 FY27), and de-risking Canopy Growth into non-voting Exchangeable Shares carried at just $21.2M with zero P&L drag. Wine & Spirits returned to positive profitability (+3.8% EBIT margin; +10.2% depletions led by Kim Crawford +11% and Mi CAMPO +51%) in Q2 FY27, while newly appointed CEO Nicholas Fink (April 2026; formerly CEO of Fortune Brands Innovations and Beam Suntory executive) executed a disciplined, earnout-weighted RTD entry via SpikedAde ($75M upfront, Oct 2026).",
    ]
    for pl_txt in pillars:
        add_bullet(doc, pl_txt, prefix="■ ", size=9.2, space_after=4.0)

    add_chart(doc, "chart_08_q2_fy27_brand_depletion_momentum.png",
              "Figure 2 - Q2 FY2027 Brand Portfolio Depletion Momentum: Next-Wave Growth Offsetting Core Softness",
              "Constellation Brands Q2 FY2027 Earnings Release (Form 8-K, Exhibit 99.1, filed October 6, 2026).")
    add_chart(doc, "chart_12_capex_moderation_and_fcf_inflection.png",
              "Figure 3 - Post-Veracruz CapEx Moderation & Free Cash Flow Inflection (FY24A–FY31E)",
              "FY2026 Form 10-K; Q2 FY2027 Form 8-K Guidance; internal draft model (Cash Flow Statement tab) [ASSUMPTION].")

    # Risk Assessment verbatim from Task 1 Section 9
    t1_secs = extract_md_sections(RESEARCH_MD)
    add_heading_2(doc, "1.2 Key Investment Risks & Disconfirming Evidence")
    render_markdown_section(doc, t1_secs.get("9. Risk Assessment", []))

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM FROM TASK 1 + INLINE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "2. Company Overview & Industry Landscape (Company 101)")

    sec2_map = [
        ("1. Company Overview", "2.1 Company Overview & Business Model",
         ("chart_05_us_sales_vs_mexico_ppe_asymmetry.png", "Figure 4 - Structural Geographic Asymmetry: 98.5% U.S. Net Sales vs. 89.4% Mexican PP&E", "FY2026 Form 10-K, Note 23 Geographic Data (as of February 28, 2026).")),
        ("2. Company History & Strategic Evolution", "2.2 Company History & Strategic Evolution",
         ("chart_06_company_milestones_timeline.png", "Figure 5 - Constellation Brands 80-Year Strategic Transformation Timeline (1945–2026)", "Constellation Brands SEC filings (FY2026 10-K, Q2 FY2027 10-Q/8-K, 2026 DEF 14A).")),
        ("3. Management Team & Corporate Governance", "2.3 Management Team & Corporate Governance", None),
        ("4. Products & Brand Portfolio", "2.4 Products & Brand Portfolio",
         ("chart_07_beer_shipments_depletions_pricing.png", "Figure 6 - Beer Segment Shipments (M Cases) & Realized Net Sales per Case ($/Case)", "FY2025/FY2026 Form 10-K MD&A; internal draft model (Revenue Model tab) [ASSUMPTION].")),
        ("5. Customers, Distribution & Go-to-Market", "2.5 Customers, Distribution & Go-to-Market",
         ("chart_09_distributor_concentration_and_ownership.png", "Figure 7 - Wholesale Distributor Concentration (FY26) & Major Beneficial Ownership (2026)", "FY2026 Form 10-K Note 22 & 2026 DEF 14A Proxy Statement (filed June 8, 2026).")),
        ("6. Industry Overview", "2.6 Beverage Alcohol Industry Overview & Secular Debates", None),
        ("7. Competitive Landscape", "2.7 Competitive Landscape & Economic Moat Assessment",
         ("chart_17_peer_ebitda_margin_vs_ev_ebitda.png", "Figure 8 - Global Beverage Alcohol Comps: LTM EBITDA Margin vs. LTM EV/EBITDA", "Comparable Companies tab; Yahoo Finance audited peer statements & close 2026-11-27.")),
        ("8. Market Opportunity (TAM / SAM / SOM)", "2.8 Addressable Market Opportunity (TAM / SAM / SOM)", None),
    ]
    for orig_key, new_hdr, chart_spec in sec2_map:
        add_heading_2(doc, new_hdr)
        render_markdown_section(doc, t1_secs.get(orig_key, []))
        if chart_spec:
            add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (FROM EXCEL MODEL)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "3. Financial Analysis, Projections & Scenario Modeling")

    add_heading_2(doc, "3.1 Historical Financial Performance & LTM Run-Rate (FY2024A–LTM Q2 FY27A)")
    add_body(doc, "Constellation Brands' recent GAAP financial history requires explicit separation between core Beer operating performance and one-time Wine & Spirits portfolio restructuring items. Between FY2024 and FY2025, consolidated net sales grew +2.5% to $10,208.7M as Beer expanded +4.6% to $8,539.8M and achieved a record 39.7% comparable operating margin ($3,394.4M). However, GAAP operating income collapsed to $354.9M in FY2025 due to $2,797.7M of Wine & Spirits goodwill/trademark impairments and $478.0M of held-for-sale write-downs ahead of the June 2025 Wine Divestitures (partially offset by the $266.0M SVEDKA gain). In FY2026, consolidated net sales declined -10.5% reported to $9,139.0M (-$845.1M from Wine & Spirits divestitures and -2.6% Beer decline on -3.8% shipments / -2.1% depletions offset by +$128.2M selective pricing), while GAAP operating income rebounded cleanly to $2,721.4M (29.8% margin; Comparable EBIT $2,943.2M or 32.2% margin).")
    add_body(doc, "Through the first six months of FY2027 (ended August 31, 2026), operating momentum turned constructively positive: consolidated net sales rose +1.4% YoY to $5,065.7M, driven by +3.9% Beer net sales growth ($4,757.1M) and +3.7% Beer shipment volume (237.2M cases) alongside stabilizing depletions (-0.5%). On a trailing twelve-month basis (LTM Q2 FY2027), STZ generated **$9,208.7M net sales**, **$4,848.5M GAAP gross profit (52.7% margin)**, **$2,783.9M GAAP EBIT (30.2% margin)**, **$2,977.9M Comparable EBIT (32.3% margin)**, **$2,658.3M operating cash flow**, and **$1,839.3M levered free cash flow (20.0% FCF margin; 7.7% LTM FCF yield)**.")

    add_chart(doc, "chart_02_consolidated_revenue_growth.png",
              "Figure 9 - Consolidated Net Sales ($M) & YoY Growth Trajectory (FY24A–FY31E)",
              "FY2026 Form 10-K; internal draft model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 10 - Revenue by Operating Segment (Stacked Area, FY24A–FY31E)",
              "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 11 - Revenue by Geography (Stacked Bar, FY24A–FY31E)",
              "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY24A - FY31E)
    ann_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    ann_hdrs = ["Income Statement ($M, except EPS)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_rows = [
        ["Beer Net Sales"] + [fmt_m(ws_rev.cell(6, c).value) for c in ann_cols],
        ["Wine & Spirits Net Sales"] + [fmt_m(ws_rev.cell(8, c).value) for c in ann_cols],
        ["Consolidated Net Sales"] + [fmt_m(ws_is.cell(8, c).value) for c in ann_cols],
        ["  YoY Net Sales Growth (%)"] + ["—" if c == 2 else fmt_pct(ws_is.cell(9, c).value) for c in ann_cols],
        ["Cost of Product Sold (COGS)"] + [fmt_m(ws_is.cell(10, c).value) for c in ann_cols],
        ["GAAP Gross Profit"] + [fmt_m(ws_is.cell(11, c).value) for c in ann_cols],
        ["  GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(12, c).value) for c in ann_cols],
        ["SG&A Expenses (incl. Marketing & SBC)"] + [fmt_m(ws_is.cell(15, c).value) for c in ann_cols],
        ["Impairments & Divestiture (Gains)/Losses"] + [fmt_m((ws_is.cell(17, c).value or 0) + (ws_is.cell(18, c).value or 0)) for c in ann_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_m(ws_is.cell(19, c).value) for c in ann_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(20, c).value) for c in ann_cols],
        ["Comparable Operating Income [Non-GAAP]"] + [fmt_m(ws_is.cell(41, c).value) for c in ann_cols],
        ["GAAP EBITDA (SBC Strictly Expensed)"] + [fmt_m(ws_is.cell(39, c).value) for c in ann_cols],
        ["Comparable EBITDA [Non-GAAP]"] + [fmt_m(ws_is.cell(42, c).value) for c in ann_cols],
        ["Interest Expense, Net"] + [fmt_m(ws_is.cell(24, c).value) for c in ann_cols],
        ["Provision for (Benefit from) Income Taxes"] + [fmt_m(ws_is.cell(26, c).value) for c in ann_cols],
        ["Net Income Attributable to CBI (GAAP)"] + [fmt_m(ws_is.cell(30, c).value) for c in ann_cols],
        ["Weighted Avg. Diluted Shares (M)"] + [f"{ws_is.cell(34, c).value:.1f}" for c in ann_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(35, c).value) for c in ann_cols],
        ["Comparable Diluted EPS ($) [Non-GAAP]"] + [fmt_eps(ws_is.cell(44, c).value) for c in ann_cols],
        ["Dividends Declared per Share ($)"] + [fmt_eps(ws_is.cell(36, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, is_rows,
        title="Table 1 - Consolidated Income Statement & GAAP-to-Comparable Summary (FY24A–FY31E)",
        bold_rows={2, 5, 9, 12, 13, 16, 18, 19}, highlight_rows={2, 9, 18, 19}, font_size=7.3,
        source="FY24A–FY26A per FY2026 Form 10-K; FY27E–FY31E per STZ_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION]."
    )

    add_heading_2(doc, "3.2 Five-Year Projection Assumptions (FY2027E–FY2031E) [ASSUMPTION]")
    add_body(doc, "Our Base Case 5-year projections anchor FY2027E squarely inside management's reaffirmed Q2 FY2027 guidance before modeling a measured, disciplined recovery from FY2028E through FY2031E:")
    proj_assumps = [
        "**Beer Net Sales & Volume/Price Algorithm (+2.6% 5Y Beer CAGR):** FY2027E Beer net sales grow +0.8% to $8,381.7M (-0.7% volume / +1.5% selective pricing), well inside management's -1% to +1% guidance range. From FY2028E–FY2031E, Beer grows +2.8% to +3.2% annually, combining steady +1.5% annual pricing with modest +1.3%–1.7% shipment volume growth led by Pacifico/Victoria distribution gains and gradual Hispanic consumer normalization.",
        "**Wine & Spirits Reset & Margin Recovery:** FY2027E W&S net sales decline -17.2% reported to $682.1M solely due to lapping $142.0M of divested March–May 2025 mainstream wine sales (flat 0.0% organic vs. -1% to +1% guidance). Post-reset, the streamlined fine-wine and craft-spirits portfolio (The Prisoner, Kim Crawford, Sea Smoke, High West, Mi CAMPO, plus SpikedAde) grows +1.5%–2.0% annually while expanding comparable EBIT margin from 1.3% in FY26 to 5.5% in FY27E (5%–6% guidance) and 10.5% by FY31E via 2025 Restructuring savings.",
        "**Consolidated Margin Architecture & Strict SBC Accounting:** Consolidated GAAP Gross Margin expands gradually from 51.6% in FY26 to 52.0% in FY27E and 52.8% by FY31E (+120 bps over 5 years) as Beer mix rises to 92.8%, Veracruz fixed-cost absorption scales, and tariff costs moderate. SG&A (inclusive of ~9.5% Beer marketing and ~0.75% Stock-Based Compensation, kept strictly expensed) edges down from 20.1% in FY27E to 19.8% by FY31E, lifting GAAP Operating Margin from 31.1% in FY27E (31%–32% guidance) to 33.0% by FY31E.",
        "**Tax Rate, Interest & Share Count:** FY2027E reflects STZ's guided ~13.0% GAAP effective tax rate (discrete H1 tax benefit) and 20.0% comparable tax rate before normalizing to 20.5% GAAP (21.0% marginal rate in DCF UFCF) from FY2028E onward. Effective interest rate on gross debt steps up modestly from 3.35% in FY27E to 4.10% by FY31E as legacy 3.60%–4.35% notes refinance near ~4.9%–5.1%. Annual share repurchases of $900M–$1,200M retire ~29M net shares over five years.",
        "**CapEx Moderation & Balance Sheet Integrity:** CapEx falls from $797.6M (8.8% of sales, ~$800M guidance) in FY27E to $670.2M (7.2%) in FY28E and $538.9M (5.3%) by FY31E as Veracruz modular construction completes. Working capital holds steady at 26.5 DSO, 115 DIO, and 80 DPO. An automated revolver/cash sweep enforces a $100M minimum cash floor, ensuring Balance Sheet Check = 0.00 and Cash Tie-Out = 0.00 across Bear, Base, and Bull scenarios.",
    ]
    for pa in proj_assumps:
        add_bullet(doc, pa, prefix="■ ", size=9.1, space_after=3.5)

    add_chart(doc, "chart_10_gross_and_operating_margins.png",
              "Figure 12 - Consolidated Gross, Comparable EBIT & GAAP EBIT Margins (FY24A–FY31E)",
              "FY2026 Form 10-K; internal draft model (Income Statement tab) [ASSUMPTION].")
    add_chart(doc, "chart_11_segment_ebit_margins.png",
              "Figure 13 - Segment Comparable Operating Margins: Beer vs. Wine & Spirits (FY24A–FY31E)",
              "FY2026 Form 10-K Note 23; internal draft model (Revenue Model tab) [ASSUMPTION].")
    add_chart(doc, "chart_15_gaap_vs_comparable_eps_bridge.png",
              "Figure 14 - GAAP Diluted EPS vs. Comparable Diluted EPS Trajectory (FY24A–FY31E)",
              "FY2026 Form 10-K; Q2 FY2027 Form 8-K Guidance; internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_13_capital_allocation_and_share_count.png",
              "Figure 15 - Capital Allocation Mix & Buyback-Driven Share Count Shrinkage (FY24A–FY31E)",
              "FY2026 Form 10-K; Q2 FY2027 Form 10-Q; internal draft model [ASSUMPTION].")
    add_chart(doc, "chart_16_leverage_and_debt_maturity_profile.png",
              "Figure 16 - Net Leverage Deleveraging (3.19x to 2.38x) & Senior Note Maturity Wall",
              "FY2026 Form 10-K Note 13; Balance Sheet tab [ASSUMPTION].")

    add_heading_2(doc, "3.3 Scenario Analysis (Bear / Base / Bull Live Model Toggle)")
    add_body(doc, "Our Excel workbook incorporates a single live `Case` selector (`Scenarios!B4`: `1=Bear`, `2=Base`, `3=Bull`) that dynamically updates all three financial statements and DCF outputs simultaneously. In the **Bear Case ($126.29; $126 rounded, -10.6%, 25% probability)**, persistent Hispanic consumer pressure, GLP-1/Gen-Z alcohol moderation, and partial tariff absorption keep 5-year revenue CAGR slightly negative (-0.3%), compress FY31E GAAP EBIT margin to 28.6%, and hold terminal valuation to 0.75% g / 9.5x Exit EV/EBITDA. In the **Bull Case ($244.30; $244 rounded, +73.1%, 20% probability)**, faster Hispanic demand recovery, national Pacifico/SpikedAde outperformance, and full Veracruz fixed-cost leverage drive +3.7% 5-year revenue CAGR, 36.0% FY31E GAAP EBIT margin, $2.87B FY31E FCF, and a partial multiple re-rating (2.00% g / 12.5x Exit EV/EBITDA).")

    scen_tbl = [
        ["Bear Case (Case 1)", "25%", "-0.3%", "28.6%", "$1,690.1M", "0.75% / 9.5x", "$126.29 ($126)", "-10.6%"],
        ["Base Case (Case 2)", "55%", "+2.2%", "33.0%", "$2,361.7M", "1.50% / 11.0x", "$188.47 ($188)", "+33.4%"],
        ["Bull Case (Case 3)", "20%", "+3.7%", "36.0%", "$2,869.3M", "2.00% / 12.5x", "$244.30 ($244)", "+73.1%"],
        ["Probability-Weighted EV", "100%", "—", "—", "—", "—", "$184.09", "+30.6%"],
    ]
    add_styled_table(
        doc, ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E EBIT%", "FY31E FCF", "Term. g / Exit", "Blended Price", "vs. $140.98"],
        scen_tbl, title="Table 2 - Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
        bold_rows={1, 3}, highlight_rows={1, 3}, font_size=7.8,
        source="Internal draft model (Scenarios & Valuation Summary tabs; verified Balance Sheet Check = 0.00 across all 3 cases) [ASSUMPTION]."
    )
    add_chart(doc, "chart_14_bear_base_bull_scenarios.png",
              "Figure 17 - Bear / Base / Bull Revenue, GAAP EPS & Levered FCF Trajectories (FY27E–FY31E)",
              "Internal draft model (Scenarios tab live toggle Cases 1/2/3) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (FROM TASK 3 MD + EXCEL MODEL + CORE CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "4. Valuation Analysis & 12-Month Price Target")
    t3_secs = extract_md_sections(VALUATION_MD)

    add_heading_2(doc, "4.1 Blended Valuation Framework & Capital Structure Bridge")
    render_markdown_section(doc, t3_secs.get("1. Executive Valuation Summary", []))
    render_markdown_section(doc, t3_secs.get("2. Capital Structure, Diluted Share Count & Enterprise Value Bridge", []))

    add_heading_2(doc, "4.2 Discounted Cash Flow (DCF) Valuation & Dual 5×5 Sensitivities")
    render_markdown_section(doc, t3_secs.get("3. Discounted Cash Flow (DCF) Valuation Analysis", []))
    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png",
              "Figure 18 - Base Case DCF Perpetuity Growth Enterprise-to-Equity Value Bridge ($B)",
              "DCF tab (Perpetuity Growth Method; WACC 6.73%, g 1.50%, EOY discounting, 169.82M diluted shares).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 19 - DCF Perpetuity Growth 5×5 Sensitivity Heatmap (WACC vs. Terminal Growth g)",
              "DCF tab live SUMPRODUCT sensitivity matrix (rows 57–62); centered on WACC 6.73% & g 1.50% ($206.70).")
    add_chart(doc, "chart_30_dcf_exit_multiple_heatmap.png",
              "Figure 20 - DCF Exit EV/EBITDA 5×5 Sensitivity Heatmap (WACC vs. Exit Multiple)",
              "DCF tab live SUMPRODUCT sensitivity matrix (rows 65–70); centered on WACC 6.73% & 11.0x Exit ($174.04).")

    add_heading_2(doc, "4.3 Global Beverage Alcohol Comparable Company Analysis")
    render_markdown_section(doc, t3_secs.get("4. Global Beverage Alcohol Comparable Company Analysis (`25%` Weight)", []))
    add_chart(doc, "chart_18_peer_multiples_comparison.png",
              "Figure 21 - Global Beverage Alcohol Peer Trading Multiples (LTM EV/EBITDA & Forward P/E)",
              "Comparable Companies tab; Yahoo Finance audited statements & market close 2026-11-27.")

    add_heading_2(doc, "4.4 Valuation Football Field, Catalysts & Risks to Target")
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 - Constellation Brands (STZ) Institutional Valuation Football Field ($/share)",
              "Valuation Summary tab (STZ_Financial_Model_2026-11-30.xlsx); Yahoo Finance close 2026-11-27 ($140.98).")
    render_markdown_section(doc, t3_secs.get("6. Key Catalysts & Risks to Price Target", []))

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "Appendix A: Extended Financial Model Tables (Cash Flow & Balance Sheet)")

    # Cash Flow Table (FY24A - FY31E)
    cf_rows = [
        ["Consolidated Net Income (Loss)"] + [fmt_m(ws_cf.cell(6, c).value) for c in ann_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(7, c).value) for c in ann_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(8, c).value) for c in ann_cols],
        ["Impairments & Non-Cash Divestiture Items"] + [fmt_m(ws_cf.cell(9, c).value) for c in ann_cols],
        ["Working Capital & Other CFO Adjustments"] + [fmt_m(sum(ws_cf.cell(r, c).value or 0 for r in range(10, 15))) for c in ann_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_m(ws_cf.cell(15, c).value) for c in ann_cols],
        ["Capital Expenditures (Purchase of PP&E)"] + [fmt_m(ws_cf.cell(18, c).value) for c in ann_cols],
        ["Acquisitions & Divestitures (Net)"] + [fmt_m((ws_cf.cell(19, c).value or 0) + (ws_cf.cell(20, c).value or 0)) for c in ann_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(21, c).value) for c in ann_cols],
        ["Net Debt Issuance / (Repayment) & Revolver"] + [fmt_m(sum(ws_cf.cell(r, c).value or 0 for r in (23, 24, 25))) for c in ann_cols],
        ["Share Repurchases (Treasury Stock)"] + [fmt_m(ws_cf.cell(26, c).value) for c in ann_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(27, c).value) for c in ann_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(29, c).value) for c in ann_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(ws_cf.cell(31, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (CFO - |CapEx|)"] + [fmt_m(ws_cf.cell(33, c).value) for c in ann_cols],
        ["  Free Cash Flow Margin (%)"] + [fmt_pct(ws_cf.cell(34, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, ["Cash Flow Statement ($M)"] + ann_hdrs[1:], cf_rows,
        title="Table A1 - Consolidated Cash Flow Statement (FY24A–FY31E)",
        bold_rows={5, 8, 12, 13, 14}, highlight_rows={5, 14}, font_size=7.3,
        source="FY24A–FY26A per FY2026 Form 10-K; FY27E–FY31E per Cash Flow Statement tab [ASSUMPTION]."
    )

    # Balance Sheet Table (FY24A - FY31E)
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in ann_cols],
        ["Accounts Receivable, Net"] + [fmt_m(ws_bs.cell(7, c).value) for c in ann_cols],
        ["Inventories"] + [fmt_m(ws_bs.cell(8, c).value) for c in ann_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(11, c).value) for c in ann_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in ann_cols],
        ["Goodwill & Intangible Assets, Net"] + [fmt_m((ws_bs.cell(14, c).value or 0) + (ws_bs.cell(15, c).value or 0)) for c in ann_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ann_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(26, c).value) for c in ann_cols],
        ["Long-Term Debt (Less Current Maturities)"] + [fmt_m(ws_bs.cell(28, c).value) for c in ann_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(30, c).value) for c in ann_cols],
        ["Total CBI Stockholders' Equity"] + [fmt_m(ws_bs.cell(38, c).value) for c in ann_cols],
        ["Noncontrolling Interests (NCI)"] + [fmt_m(ws_bs.cell(39, c).value) for c in ann_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(40, c).value) for c in ann_cols],
        ["Total Liabilities & Equity (BS Check = 0.00)"] + [fmt_m(ws_bs.cell(41, c).value) for c in ann_cols],
        ["Memo: Total Gross Debt"] + [fmt_m(ws_bs.cell(31, c).value) for c in ann_cols],
        ["Memo: Net Debt / Comparable EBITDA (x)"] + [f"{ws_bs.cell(47, c).value:.2f}x" for c in ann_cols],
    ]
    add_styled_table(
        doc, ["Balance Sheet Highlights ($M)"] + ann_hdrs[1:], bs_rows,
        title="Table A2 - Consolidated Balance Sheet & Leverage Summary (FY24A–FY31E)",
        bold_rows={3, 6, 9, 12, 13, 14, 15}, highlight_rows={6, 13, 15}, font_size=7.3,
        source="FY24A–FY26A per FY2026 Form 10-K; FY27E–FY31E per Balance Sheet tab (Balance Check = 0.00 every period) [ASSUMPTION]."
    )

    # Appendix B: Data Sources & References (Clickable Hyperlinks)
    add_heading_1(doc, "Appendix B: Data Sources & Primary Filing References")
    render_markdown_section(doc, t1_secs.get("10. Data Sources & References", []))

    # Appendix C: Mandatory Disclosures & Important Disclaimers
    add_heading_1(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally or published in any form prior to formal institutional review and compliance approval.",
        "**Not Investment Advice:** This internal draft is prepared strictly for analytical workflow evaluation and informational discussion. Nothing herein constitutes personalized investment advice, a recommendation, a solicitation, or an offer to buy, sell, or hold any security of Constellation Brands, Inc. (NYSE: STZ) or any comparable company referenced.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are sourced directly from Constellation Brands, Inc.'s primary SEC filings (FY2026 Form 10-K filed April 22, 2026; Q2 FY2027 Form 10-Q filed October 7, 2026; Q2 FY2027 Form 8-K filed October 6, 2026; 2026 DEF 14A filed June 8, 2026) and verified via SEC EDGAR XBRL. Market prices, Treasury yields (^TNX), FX rates, and peer financials reflect Yahoo Finance market close as of November 27, 2026. GAAP and Non-GAAP (Comparable) metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is kept strictly expensed in GAAP EBIT and DCF UFCF. All forward projections, scenarios, and valuation assumptions represent illustrative draft analyst estimates ([ASSUMPTION]) subject to independent verification.",
        "**Standardized Rating Scale:** Ratings follow the internal 12-month expected return scale: Buy (>= +15.0%), Hold (-10.0% to +15.0%), and Sell (<= -10.0%).",
    ]
    for dtxt in disclosures:
        add_bullet(doc, dtxt, prefix="■ ", size=8.6, space_after=3.5)

    sign_tbl = [
        ["Lead Analyst Sign-Off", "[ANALYST NAME — REVIEW REQUIRED]", "Status: PENDING"],
        ["Supervisory Analyst Review", "[SUPERVISORY REVIEW — PENDING]", "Status: PENDING"],
        ["Draft Staging Date / Market Close", "November 30, 2026 / November 27, 2026", "Model: STZ_Financial_Model_2026-11-30.xlsx"],
    ]
    add_styled_table(doc, ["Review Gate", "Responsible Party / Reference", "Verification Status"], sign_tbl,
                     title="Internal Analyst Review Sign-Off Block", font_size=8.4, col_widths=[2.1, 3.1, 2.0])

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional initiation report DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
