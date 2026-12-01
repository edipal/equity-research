#!/usr/bin/env python3
"""
United Therapeutics Corporation (NASDAQ: UTHR) — Institutional Initiation Report DOCX Assembler
Builds research/companies/UTHR/reports/UTHR_Initiation_Report_2026-11-30.docx programmatically
from UTHR_Financial_Model_2026-11-30.xlsx (data_only=True), UTHR_Research_Document_2026-11-30.md,
UTHR_Valuation_Analysis_2026-11-30.md, and all 24 300-DPI PNG charts.
Zero raw markdown tokens; zero drive.google.com URLs; Calibri institutional typography.
"""

from __future__ import annotations

import re
from pathlib import Path
import docx
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
MODEL_XLSX = REPO_ROOT / "research" / "companies" / "UTHR" / "models" / "UTHR_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = REPO_ROOT / "research" / "companies" / "UTHR" / "reports" / "UTHR_Research_Document_2026-11-30.md"
VALUATION_MD = REPO_ROOT / "research" / "companies" / "UTHR" / "reports" / "UTHR_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = REPO_ROOT / "research" / "companies" / "UTHR" / "reports" / "charts"
OUT_DOCX = REPO_ROOT / "research" / "companies" / "UTHR" / "reports" / "UTHR_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LIGHT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
ALT_ROW_HEX = "F5F8FC"
GREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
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


def remove_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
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
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "19")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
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


def clean_md_str(s: str) -> str:
    """Remove backticks and convert markdown links [text](url) -> text cleanly."""
    s = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1", s)
    s = s.replace("`", "")
    return s


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse **bold** and *italic* inline tokens cleanly without leaving raw markdown syntax."""
    text = clean_md_str(text)
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_heading_bar(doc: Document, title: str, level: int = 1) -> None:
    if level == 1:
        h = doc.add_heading(title, level=1)
        h.paragraph_format.space_before = Pt(12)
        h.paragraph_format.space_after = Pt(5)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = NAVY_RGB
        # Bottom accent border under H1
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        h = doc.add_heading(title, level=2)
        h.paragraph_format.space_before = Pt(9)
        h.paragraph_format.space_after = Pt(3)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(11.5)
            run.font.bold = True
            run.font.color.rgb = NAVY_RGB
    else:
        h = doc.add_heading(title, level=3)
        h.paragraph_format.space_before = Pt(6)
        h.paragraph_format.space_after = Pt(2)
        for run in h.runs:
            run.font.name = "Calibri"
            run.font.size = Pt(10.5)
            run.font.bold = True
            run.font.color.rgb = DARK_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, symbol: str = "• ", space_after: float = 3.0, font_size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"
    r0.font.size = Pt(font_size)
    r0.font.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(9.5)
    cr.font.bold = True
    cr.font.color.rgb = NAVY_RGB

    ip = doc.add_paragraph()
    ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ip.paragraph_format.space_before = Pt(0)
    ip.paragraph_format.space_after = Pt(1.5)
    ip.paragraph_format.keep_with_next = True
    ip.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.italic = True
    sr.font.color.rgb = SLATE_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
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
        tr = tp.add_run(title)
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.bold = True
        tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=50, bottom=50, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(clean_md_str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in highlight_rows
        is_bld = i in bold_rows or is_hl
        bg = MED_BLUE_HEX if is_hl else (ALT_ROW_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=40, bottom=40, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            raw_cell = str(val)
            if is_bld:
                r = p.add_run(clean_md_str(raw_cell).replace("**", "").replace("*", ""))
                r.font.name = "Calibri"
                r.font.size = Pt(font_size)
                r.font.bold = True
                r.font.color.rgb = DARK_RGB
            else:
                add_rich_runs(p, raw_cell, font_size=font_size, base_color=DARK_RGB)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.font.italic = True
        sr.font.color.rgb = SLATE_RGB


def fmt_m(v, dec=1):
    if v is None:
        return "—"
    v = float(v)
    if abs(v) < 0.05:
        return "—"
    return f"(${abs(v):,.{dec}f})" if v < 0 else f"${v:,.{dec}f}"


def fmt_p(v, dec=1):
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_x(v):
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{float(v):.1f}x"


def fmt_px(v):
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Parse numbered H2 sections from UTHR_Research_Document_2026-11-30.md."""
    text = md_path.read_text(encoding="utf-8")
    sections: dict[str, list[str]] = {}
    curr = "HEADER"
    sections[curr] = []
    for line in text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert markdown lines (headings, bullets, tables, prose) into native Word styles."""
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            bold_r = {idx for idx, r in enumerate(trows) if r and ("Total" in r[0] or "Blended" in r[0] or "**" in r[0])}
            add_styled_table(doc, hdrs, trows, bold_rows=bold_r, font_size=8.0)
            continue
        if line.startswith("### "):
            add_heading_bar(doc, clean_md_str(line[4:].strip()), level=3)
            i += 1
            continue
        if line.startswith("- "):
            add_bullet(doc, line[2:].strip(), symbol="• ")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", line), symbol="▪ ")
            i += 1
            continue
        if line.startswith("*Source:") and line.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(5)
            sr = sp.add_run(clean_md_str(line.strip("*")))
            sr.font.name = "Calibri"
            sr.font.size = Pt(8.0)
            sr.font.italic = True
            sr.font.color.rgb = SLATE_RGB
            i += 1
            continue
        add_body(doc, line)
        i += 1


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wa = wb["WACC"]
    ws_dc = wb["DCF"]
    ws_co = wb["Comparable Companies"]
    ws_va = wb["Valuation Summary"]

    spot = float(ws_va["B7"].value)
    tgt = float(ws_va["B18"].value)
    tgt_raw = float(ws_va["B17"].value)
    upside = float(ws_va["B19"].value)
    rating = str(ws_va["B20"].value)
    mcap = float(ws_va["B11"].value)
    ev = float(ws_va["B16"].value)
    cash_tot = float(ws_va["B15"].value)
    dil_sh = float(ws_va["B10"].value)
    wacc = float(ws_wa["C30"].value)
    term_g = float(ws_dc["C44"].value)
    dcf_perp = float(ws_dc["C57"].value)
    dcf_exit = float(ws_dc["C68"].value)
    comps_eb = float(ws_co["G27"].value)
    w52_lo = float(ws_va["B8"].value)
    w52_hi = float(ws_va["B9"].value)

    doc = Document()

    # Configure page margins (0.65" top/bottom, 0.70" left/right -> 7.1" content width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.62)
        sec.bottom_margin = Inches(0.62)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | United Therapeutics Corp. (NASDAQ: UTHR) | Initiating Coverage")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.italic = True
        hr.font.color.rgb = SLATE_RGB

        # Running footer (pages 2+) with PAGE of NUMPAGES
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Date: 2026-11-30   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = SLATE_RGB
        r_pg = ftr.add_run()
        r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = SLATE_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = SLATE_RGB
        r_np = ftr.add_run()
        r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = SLATE_RGB
        add_field(r_np, "NUMPAGES")

        # First-page footer
        fp_ftr = sec.first_page_footer.paragraphs[0]
        fp_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = fp_ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Anchor: November 27, 2026 | Page 1")
        ffr.font.name = "Calibri"
        ffr.font.size = Pt(7.5)
        ffr.font.italic = True
        ffr.font.color.rgb = SLATE_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET (TIGHT 1-PAGE LAYOUT)
    # =========================================================================
    # Top Draft Banner
    b_tbl = doc.add_table(rows=2, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(b_tbl)
    c0 = b_tbl.rows[0].cells[0]
    set_cell_shading(c0, "8B0000")
    set_cell_margins(c0, top=35, bottom=35, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"; r0.font.size = Pt(8.5); r0.font.bold = True; r0.font.color.rgb = WHITE_RGB

    c1 = b_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR)")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(12.5); r1a.font.bold = True; r1a.font.color.rgb = WHITE_RGB
    p1b = c1.add_paragraph()
    p1b.paragraph_format.space_before = Pt(1); p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("Healthcare — Rare Disease & Cardiopulmonary Biotechnology   |   Report Date: November 30, 2026   |   Market Anchor: November 27, 2026")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.2); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Page 1 Top Split: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    remove_table_borders(top_tbl)
    tblPr = top_tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="10224" w:type="dxa"/>'))
    left_c = top_tbl.rows[0].cells[0]
    right_c = top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.40)
    right_c.width = Inches(4.70)
    grid_cols = top_tbl._tbl.tblGrid.findall(qn("w:gridCol"))
    if len(grid_cols) == 2:
        grid_cols[0].set(qn("w:w"), "3456")
        grid_cols[1].set(qn("w:w"), "6768")
    left_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="3456" w:type="dxa"/>'))
    right_c._tc.get_or_add_tcPr().append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="6768" w:type="dxa"/>'))
    set_cell_shading(left_c, ALT_ROW_HEX)
    set_cell_margins(left_c, top=55, bottom=55, left=70, right=65)
    set_cell_margins(right_c, top=30, bottom=30, left=55, right=15)

    # Rating box lines
    lp = left_c.paragraphs[0]
    lp.paragraph_format.space_before = Pt(0); lp.paragraph_format.space_after = Pt(2)
    rl = lp.add_run(f"Rating:  {rating.upper()}")
    rl.font.name = "Calibri"; rl.font.size = Pt(11.5); rl.font.bold = True; rl.font.color.rgb = GREEN_RGB

    box_lines = [
        ("Price (2026-11-27):", f"${spot:,.2f}"),
        ("12M Target Price:", f"${tgt:,.2f} ({upside*100:+.1f}%)"),
        ("52-Week Range:", f"${w52_lo:,.2f} – ${w52_hi:,.2f}"),
        ("Market Cap (Dil.):", f"${mcap/1000:.2f}B (${mcap:,.0f}M)"),
        ("Enterprise Value:", f"${ev/1000:.2f}B (${ev:,.0f}M)"),
        ("Cash & Mkt. Sec.:", f"${cash_tot/1000:.2f}B ($0 Debt)"),
        ("Diluted Shares:", f"{dil_sh:.3f}M (TSM)"),
        ("Bear / Base / Bull:", "$426 / $705 / $1,023"),
    ]
    for k, v in box_lines:
        p = left_c.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(1.5)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(8.0); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.0); rv.font.color.rgb = DARK_RGB

    ap = left_c.add_paragraph()
    ap.paragraph_format.space_before = Pt(4); ap.paragraph_format.space_after = Pt(0)
    ar1 = ap.add_run("Analyst Review Block\n")
    ar1.font.name = "Calibri"; ar1.font.size = Pt(7.8); ar1.font.bold = True; ar1.font.color.rgb = NAVY_RGB
    ar2 = ap.add_run("Prepared for: [ANALYST NAME — REVIEW REQUIRED]\nDate: November 30, 2026\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ar2.font.name = "Calibri"; ar2.font.size = Pt(7.4); ar2.font.color.rgb = SLATE_RGB

    # Right cell: Figure 1
    rp = right_c.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp.paragraph_format.space_before = Pt(0); rp.paragraph_format.space_after = Pt(1)
    rp.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.35))
    rsp = right_c.add_paragraph()
    rsp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rsp.paragraph_format.space_before = Pt(0); rsp.paragraph_format.space_after = Pt(0)
    rsr = rsp.add_run("Figure 1: UTHR 24M Indexed Price vs. S&P 500, IBB & XBI (Source: Yahoo Finance, 2026-11-27)")
    rsr.font.name = "Calibri"; rsr.font.size = Pt(7.2); rsr.font.italic = True; rsr.font.color.rgb = SLATE_RGB

    # Thesis Headline Bar
    bar_tbl = doc.add_table(rows=1, cols=1)
    bar_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(bar_tbl)
    bc = bar_tbl.rows[0].cells[0]
    set_cell_shading(bc, LIGHT_BLUE_HEX)
    set_cell_margins(bc, top=35, bottom=35, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — BUY ($705.00 PT, +17.9%) | PH-ILD MONOPOLY RESTORED, IPF & RALINEPAG INFLECTION AHEAD")
    br.font.name = "Calibri"; br.font.size = Pt(9.2); br.font.bold = True; br.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets (tight for 1-page fit)
    p1_bullets = [
        "**PH-ILD Exclusivity Secured Through 2042 Post-Liquidia Settlement.** Following the Sept 30, 2026 Delaware ruling upholding UTHR's '327 patent, the Oct 13, 2026 settlement pays UTHR $330.4M and forces Liquidia to strip PH-ILD from Yutrepia's FDA label (Q3 2026 10-Q). Re-monopolizing ~30,000 U.S. PH-ILD patients re-accelerates Tyvaso DPI ($1,374.0M LTM) to $2,040M by FY2031E [ASSUMPTION].",
        "**High-Margin IPF & PPF Expansion Anchored by April 26, 2027 PDUFA.** Replicate NEJM-published Phase 3 trials TETON-1 (+130.1 mL FVC) and TETON-2 (+95.6 mL; integrated +111.8 mL, p < 0.0001) open a ~100,000-patient U.S. IPF market (~200,000 PPF reading out 2H 2027) using internally manufactured Nebulized Tyvaso (95.4% FY2025 gross margin vs. 83.7% DPI), lifting Base consolidated gross margins from 86.2% (FY2026E) to 89.8% (FY2031E) [ASSUMPTION].",
        "**Once-Daily Ralinepag & $525M Arena Royalty Buyout + $3.54B Net Cash Fortress.** Ralinepag cut PAH clinical worsening by 55% (HR 0.45, p < 0.0001) and UTHR's Nov 3, 2026 $525.0M Arena buyout permanently eliminates all royalties. Even buffering ~6 months for ScinoPharm Taiwan's FDA OAI risk (modeling Q1 2028E launch), ralinepag reaches $515M by FY2031E alongside $1.2B-$1.4B/yr buybacks under the fresh $2.0B Oct 2026 authorization [ASSUMPTION].",
        "**Compelling 13.8x FY2027E EV/EBITDA Valuation with Free Organ-Manufacturing Option.** At $597.72, UTHR trades at a 17% EV/EBITDA discount to 9 profitable biopharma peers (16.7x median) despite superior 48.1% FY2027E EBITDA margins (vs. 33.9% median), 11.3% 5Y Base revenue CAGR, and 100% expensed SBC and Organ Manufacturing R&D (UKidney/UHeart/miroliverELAP). Our 60% DCF ($705.21) / 40% Comps ($707.42) blend yields a $705.00 PT (+17.9%).",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, symbol="■ ", space_after=2.5, font_size=8.2)

    # Page 1 Compact Financial & Valuation Summary Table (FY2024A - FY2028E)
    p1_cols = [4, 5, 7, 8, 9]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Metric (GAAP, $M except per-share)", "FY2024A", "FY2025A", "FY2026E*", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["Revenue Growth (%)"] + [fmt_p(ws_is.cell(8, c).value) for c in p1_cols],
        ["Gross Margin (%)"] + [fmt_p(ws_is.cell(11, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(20, c).value) for c in p1_cols],
        ["EBITDA Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(36, c).value) for c in p1_cols],
        ["EV / Revenue (x, at Spot $597.72)"] + [fmt_x(ev / float(ws_is.cell(7, c).value)) for c in p1_cols],
        ["EV / EBITDA (x, at Spot $597.72)"] + [fmt_x(ev / float(ws_is.cell(20, c).value)) for c in p1_cols],
        ["P / E (x, at Spot $597.72)"] + [fmt_x(spot / float(ws_is.cell(36, c).value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        bold_rows={0, 3, 5, 7},
        font_size=7.6,
        source="UTHR FY2025 10-K, Q3 2026 10-Q, internal Base model [ASSUMPTION]. *FY26E GAAP EBITDA/EPS reflect -$658.6M one-time Thymmune/Arena R&D & +$330.4M Liquidia gain."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_p.paragraph_format.space_after = Pt(6)
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')

    toc_guide = [
        ("Page 1", "Initiating Coverage Summary Tearsheet (Rating, 12M Target, Key Bullets, Summary Table)"),
        ("Section 1", "Investment Thesis, Key Catalysts & Comprehensive Risk Assessment"),
        ("Section 2", "Company Overview (Company 101: Business, History, Management, Products, GTM, Industry, Competition, TAM)"),
        ("Section 3", "Financial Analysis, Disaggregated Revenue Build, Projection Assumptions & Scenarios"),
        ("Section 4", "Valuation Analysis (WACC, 5-Year Mid-Year DCF, Sensitivities, Trading Comps, Football Field)"),
        ("Appendix A", "Extended Financial Model Tables (Disaggregated Revenue, Cash Flow Statement & Balance Sheet)"),
        ("Appendix B", "Data Sources & Primary Regulatory References"),
        ("Appendix C", "Disclosures & Important Disclaimers (Mandatory Analyst Review Sign-Off)"),
    ]
    add_styled_table(doc, ["Report Section", "Coverage Scope"], [[a, b] for a, b in toc_guide],
                     title="Report Navigation Guide", font_size=8.5, col_widths=[1.4, 5.7])

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & RISK ASSESSMENT", level=1)
    add_body(
        doc,
        "We initiate coverage of **United Therapeutics Corporation (NASDAQ: UTHR)** with a **Buy** rating and a **12-month Price Target of $705.00** (blended raw target $706.10, rounded to nearest $5), representing **+17.9% upside** (+17.95% exact) from the November 27, 2026 closing price of **$597.72**. Trading at just **13.8x FY2027E EV/EBITDA** vs. our 9-peer biopharmaceutical median of **16.7x**, UTHR is priced as a single-cycle PAH franchise facing generic and competitive erosion—overlooking three landmark 2026 fundamental inflection points that simultaneously re-monopolize PH-ILD through 2042, expand UTHR's U.S. addressable patient base more than 4.5x into IPF and PPF, and eliminate all commercial royalties on once-daily oral ralinepag while funding a multi-platform Organ Manufacturing option entirely out of internal cash flow."
    )

    add_heading_bar(doc, "Four Quantified Investment Thesis Pillars", level=2)
    pillars = [
        "**Pillar 1 — Legal Re-Monopolization of PH-ILD Through 2042 Restores Tyvaso DPI Durability:** During 9M 2026, Total Tyvaso revenue flattened YoY ($1,413.9M vs. $1,413.9M in 9M 2025) as Liquidia's June 2025 launch of *Yutrepia* captured early PH-ILD and PAH switch share. That overhang was decisively resolved on September 30, 2026 when the U.S. District Court for the District of Delaware held that *Yutrepia* infringes UTHR's `'327` patent (expiring February 3, 2042), leading to the October 13, 2026 Settlement Agreement (Q3 2026 Form 10-Q, Note 12). Under binding settlement terms, Liquidia pays UTHR $330.4M in cash damages ($185.0M received October 19, 2026; $72.7M due February 1, 2027; $72.7M due April 30, 2027), strips PH-ILD from *Yutrepia*'s FDA label, mandates Group 1 PAH certification checkboxes on every prescription, and halts its *ASCENT* PH-ILD trial. With ~30,000 U.S. PH-ILD patients protected for 15+ years, we project Tyvaso DPI to grow from $1,418.0M in FY2026E to $2,040.0M by FY2031E [ASSUMPTION].",
        "**Pillar 2 — TETON IPF & PPF Open a 300,000-Patient Fibrotic Lung Market at 95.4% Product Gross Margins:** Replicate Phase 3 trials *TETON-2* (+95.6 mL FVC, n=597) and *TETON-1* (+130.1 mL FVC, n=598; integrated +111.8 mL, p < 0.0001, *NEJM* March & May 2026) demonstrated disease-modifying efficacy on top of *Ofev* and pirfenidone across all subgroups. FDA accepted the IPF sNDA with a **PDUFA action date of April 26, 2027** (~100,000 U.S. IPF patients), EMA accepted partner Grupo Ferrer's MAA in October 2026, and *TETON-PPF* (n=754, ~200,000 U.S. PPF patients) completed enrollment in August 2026 for a 2H 2027 readout. Crucially, Nebulized Tyvaso is manufactured internally at a **95.4% gross margin** (vs. 83.7% on MannKind-supplied Tyvaso DPI), propelling Base Case Nebulized Tyvaso sales from $504.0M (FY2026E) to $1,740.0M (FY2031E) and expanding consolidated gross margins by +360 bps to 89.8% [ASSUMPTION].",
        "**Pillar 3 — Once-Daily Oral Ralinepag Refreshes PAH with 0% Future Royalty Burden:** In March 2026, Phase 3 *ADVANCE OUTCOMES* demonstrated a **55% reduction in PAH clinical worsening (HR 0.45, p < 0.0001)** on top of dual background therapy, positioning once-daily ralinepag favorably against J&J's twice-daily *Uptravi* (>$1.9B global / >$1.5B U.S. sales in 2025). On November 3, 2026, UTHR paid $525.0M to Arena Pharmaceuticals (Pfizer) to permanently extinguish all low double-digit commercial royalties. While we prudently incorporate a ~6-month CRL buffer for contract API supplier ScinoPharm Taiwan's September 2026 FDA OAI inspection—shifting our Base Case launch from June 2027 to Q1 2028E—we model risk-adjusted ralinepag revenue scaling to $515.0M by FY2031E [ASSUMPTION].",
        "**Pillar 4 — Debt-Free Fortress Balance Sheet, Aggressive Share Retirement & Free Organ-Manufacturing Call Option:** As of September 30, 2026, UTHR held **$3,535.7M in cash and marketable securities** ($77.19/share) and **$0.0M gross debt** ($2.5B revolver extended to April 2031 undrawn). Management retired $4.0B of stock during FY2024–9M 2026 and authorized an additional **$2.0B** on October 21, 2026, shrinking our projected diluted share count from 45.6M (FY2026E) to 39.0M (FY2031E) [ASSUMPTION]. Simultaneously, our DCF expenses 100% of SBC ($157M–$188M/yr) and 100% of Organ Manufacturing R&D/CapEx (three completed cGMP DPF facilities in VA/MN/TX; FDA-cleared clinical trials for *UKidney*, *UThymoKidney*, *UHeart*, plus RMAT-designated *miroliverELAP* and *Thymmune*) while assigning just $25M of nominal FY2031E organ revenue—offering investors a zero-cost call option on transformative transplant medicine.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, symbol="■ ", space_after=4.0)

    # Disconfirming evidence & risks summary table
    add_heading_bar(doc, "Balanced Risk Assessment & Disconfirming Evidence", level=2)
    add_body(
        doc,
        "Honest institutional coverage requires weighing disconfirming evidence alongside our Buy thesis. Most notably: (1) 9M 2026 Total Tyvaso revenue was flat YoY ($1,413.9M) prior to the October Liquidia settlement, confirming real competitive friction in Group 1 PAH from *Yutrepia* and Merck's *Winrevair*; (2) ScinoPharm Taiwan's FDA cGMP **OAI** classification poses an immediate CRL risk to ralinepag's June 24, 2027 PDUFA; (3) Nebulized Tyvaso's four-times-daily nebulizer regimen faces convenience hurdles against Boehringer Ingelheim's newly approved oral *Jascayd* (Oct 2025) and generic pirfenidone in IPF; (4) Delaware PBC governance and CEO Martine Rothblatt's (age 71) long-horizon organ vision create capital-allocation monitoring risk following $658.6M in 2026 BD outlays ($525M Arena + $140M Thymmune); and (5) 79.6% of Base DCF EV resides in terminal value, creating material rate sensitivity (+100 bps WACC lowers Base DCF to $614.67)."
    )

    risk_tbl_rows = [
        ["Company", "Ralinepag ScinoPharm OAI / CRL", "High", "Mod-High", "6-18M launch delay; buffered to Q1 2028E in Base; Silver Spring API qualification underway"],
        ["Company", "Treprostinil Concentration (~91% Rev)", "Moderate", "High", "MannKind DPI sole-supply & $34.4M 9M26 reserve; mitigated by internal Nebulized & Ralinepag"],
        ["Company", "Distributor Concentration (87% Rev)", "Low-Mod", "High", "Accredo (51%) & CVS Specialty (36%); mitigated by non-exclusive agreements & clinical need"],
        ["Company", "Key-Person (CEO 71) & PBC Governance", "Moderate", "Moderate", "PBC charter permits organ CapEx priority; offset by COO M. Benkowitz & $4B+ buybacks"],
        ["Company", "Boehringer / Payer Litigation", "Moderate", "Low-Mod", "Boehringer ILD salesforce trade-secret suit in discovery; CVC payer appeals pending"],
        ["Industry", "PAH Competition (Winrevair/Yutrepia/TPIP)", "High", "High", "Yutrepia remains in PAH; Winrevair add-on pressure; Insmed once-daily TPIP post-2029"],
        ["Industry", "IPF Nebulizer Convenience & Payers", "Mod-High", "High", "4x/day nebulizer vs. oral Jascayd/pirfenidone; DPI IPF Ph3 & SMI follow-ons mitigate"],
        ["Industry", "IRA Redesign & MFN / GLOBE Pricing", "Mod-High", "High", "IPF/PPF volume increases Medicare scrutiny; $2,000 Part D OOP cap aids adherence"],
        ["Financial", "Organ Mfg R&D & CapEx Burn", "Moderate", "Moderate", "3 DPF sites built; $250M-$320M/yr R&D fully expensed in Base DCF; staggered CapEx"],
        ["Financial", "Unituxin Single-Site Supply", "Moderate", "Low-Mod", "Japan 2025 supply limits; third-party backup biologic site qualification multi-year"],
        ["Macro", "Interest Rate / Terminal Value Sensitivity", "Moderate", "Moderate", "4.94% 10Y UST; TV = 79.6% of EV; +50bps WACC = -$54/sh (offset by higher interest income)"],
    ]
    add_styled_table(
        doc,
        ["Category", "Risk Factor", "Likelihood", "Severity", "Quantified Impact & Mitigants"],
        risk_tbl_rows,
        title="Table 1: United Therapeutics Risk Matrix Across Four Categories",
        source="UTHR FY2025 Form 10-K (Item 1A), Q3 2026 Form 10-Q (Part II, Item 1A), internal draft analysis.",
        font_size=7.8,
        col_widths=[0.85, 1.85, 0.80, 0.80, 2.80],
    )

    # =========================================================================
    # SECTION 2: COMPANY OVERVIEW (COMPANY 101 — VERBATIM FROM TASK 1 + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)
    secs = parse_md_sections(RESEARCH_MD)

    c101_order = [
        ("1. COMPANY OVERVIEW", "2.1 Business Description & Scale", None),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Milestones", ("chart_07_company_milestones_timeline.png", "Figure 7 - United Therapeutics Corporate, Regulatory & Organ Manufacturing Timeline (1996-2027E)", "UTHR FY2025 Form 10-K (Item 1) & Q3 2026 Form 10-Q.")),
        ("3. MANAGEMENT TEAM & GOVERNANCE", "2.3 Management Team, Governance & Ownership", ("chart_18_distributor_and_ownership.png", "Figure 18 - Channel Concentration (FY2025 10-K) & Ownership Structure (2026 DEF 14A)", "UTHR FY2025 Form 10-K (Note 13) & 2026 DEF 14A Proxy Statement (as of April 10, 2026).")),
        ("4. PRODUCTS & SERVICES", "2.4 Commercial Portfolio, Late-Stage Pipeline & Organ Manufacturing", [
            ("chart_05_tyvaso_franchise_evolution.png", "Figure 5 - Total Tyvaso Franchise Trajectory: DPI + Nebulized IPF/PPF Ramp", "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; Base Case projections [ASSUMPTION]."),
            ("chart_06_product_gross_margins.png", "Figure 6 - Disclosed FY2025A Product-Level Gross Margins (%)", "UTHR FY2025 Form 10-K (Note 13, filed February 25, 2026)."),
            ("chart_17_clinical_pipeline_catalysts.png", "Figure 17 - United Therapeutics Cardiopulmonary & Organ Manufacturing Pipeline Status", "UTHR Q3 2026 Form 10-Q (pp. 28-32, filed November 4, 2026)."),
        ]),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Specialty Distribution & Go-to-Market", None),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Structure & Regulatory Backdrop", None),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Assessment", ("chart_16_competitive_positioning_matrix.png", "Figure 16 - Cardiopulmonary & IPF Competitive Positioning Matrix", "Qualitative competitive assessment based on UTHR FY2025 10-K & Q3 2026 10-Q [ASSUMPTION].")),
        ("8. MARKET OPPORTUNITY (TAM)", "2.8 Market Opportunity & Addressable Patient Expansion", ("chart_15_tam_patient_expansion.png", "Figure 15 - Order-of-Magnitude U.S. Addressable Patient Expansion Across Indications", "UTHR FY2025 Form 10-K (Item 1) & Q3 2026 Form 10-Q (pp. 28-30).")),
    ]
    for md_key, sub_hdr, chart_spec in c101_order:
        add_heading_bar(doc, sub_hdr, level=2)
        if md_key in secs:
            render_md_lines(doc, secs[md_key])
        if chart_spec:
            if isinstance(chart_spec, list):
                for cf, cc, cs in chart_spec:
                    add_chart(doc, cf, cc, cs, width_inches=5.85)
            else:
                add_chart(doc, chart_spec[0], chart_spec[1], chart_spec[2], width_inches=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_heading_bar(doc, "3.1 Historical Financial Performance (FY2022A–LTM Q3 2026A)", level=2)
    add_body(
        doc,
        "United Therapeutics delivered exceptional historical compounding across FY2022A–FY2025A: consolidated revenue expanded at an **18.0% 3-year CAGR** from **$1,936.3M** (FY2022A) to **$3,182.7M** (FY2025A), driven primarily by the May 2022 commercial launch of *Tyvaso DPI* ($158.3M → $1,292.5M) and resilient growth in *Orenitram* ($325.1M → $496.9M). GAAP operating income climbed from **$979.7M** (FY2022A) to **$1,492.5M** (FY2025A, 46.9% EBIT margin), GAAP net income nearly doubled from **$727.3M** ($15.00 diluted EPS) to **$1,334.7M** ($27.86 diluted EPS), and operating cash flow scaled from **$802.5M** to **$1,561.2M** (FY2023 & FY2025 Form 10-K)."
    )
    add_body(
        doc,
        "Across the first nine months of 2026 (9M 2026A), revenue growth temporarily paused at **$2,397.3M** (+0.2% YoY vs. $2,392.5M in 9M 2025A; **LTM Q3 2026A = $3,187.5M**), reflecting initial *Yutrepia* PH-ILD/PAH competitive launches prior to the October 13, 2026 settlement, though Q3 2026 rebounded to a record **$832.5M** (+4.1% YoY, with Tyvaso DPI +12.6% YoY to $378.5M and Orenitram +10.6% YoY to $145.0M). Importantly, 9M 2026 GAAP profitability included three major non-recurring or strategic items disclosed in the Q3 2026 Form 10-Q: (i) **$34.4M** in COGS Tyvaso DPI supply-agreement inventory reserves, (ii) **$133.6M** in Q3 2026 R&D IPR&D expense for the July 1, 2026 Thymmune acquisition, and (iii) a **-$66.5M** Q3 2026 SG&A benefit reversing the legacy Sandoz litigation accrual upon settlement. Entering Q4 2026E, GAAP results will further absorb the **$525.0M** November 3 Arena ralinepag royalty buyout (R&D expense) partially offset by the **+$330.4M** Liquidia settlement gain (Other Income, Net), establishing a clean, de-risked operating baseline for FY2027E."
    )

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue ($M) & YoY Growth (FY2022A–FY2031E)", "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; internal Base Case model [ASSUMPTION].")

    add_heading_bar(doc, "3.2 Disaggregated Revenue Model & Projection Assumptions (FY2026E–FY2031E)", level=2)
    add_body(
        doc,
        "Our Base Case financial model projects consolidated revenue compounding at an **11.3% 5-year CAGR** from **$3,236.7M in FY2026E to $5,519.0M in FY2031E** `[ASSUMPTION]`, anchored by explicit product-by-product and geographic builds reconciling to `$0.00` every period:"
    )
    rev_assump_bullets = [
        "**Tyvaso DPI ($1,418.0M FY26E → $2,040.0M FY31E, +7.5% CAGR):** Liquidia's mandatory PH-ILD label withdrawal restores UTHR's monopoly over ~30,000 U.S. PH-ILD patients through 2042, driving renewed double-digit growth in FY2027E (+11.1%) and FY2028E (+10.8%) before maturing to +3%–5% as Group 1 PAH faces steady *Yutrepia* and *Winrevair* friction `[ASSUMPTION]`.",
        "**Nebulized Tyvaso ($504.0M FY26E → $1,740.0M FY31E, +28.1% CAGR):** Primary consolidated growth catalyst. Incorporates an 85% risk-adjusted April 26, 2027 FDA IPF approval (~100,000 U.S. patients) and 55% risk-adjusted H2 2028 PPF expansion (*TETON-PPF*, ~200,000 patients), capturing ~5%–7% peak U.S. fibrotic lung penetration by FY2031E (plus EMA IPF adoption via Grupo Ferrer) at ~95% incremental product gross margins `[ASSUMPTION]`.",
        "**Ralinepag ($0 FY26E → $515.0M FY31E):** Buffers ~6 months for ScinoPharm Taiwan OAI remediation (commercial launch Q1 2028E vs. June 2027 PDUFA; nominal $15M FY27E stocking/early access), ramping to capture ~25% of the >$1.5B U.S. *Uptravi* oral IP-agonist pool with 0% future royalty burden post-Arena buyout `[ASSUMPTION]`.",
        "**Remodulin ($496.0M → $404.0M) & Orenitram ($553.0M → $475.0M):** Modeled conservatively with gradual ~-4%/yr Remodulin erosion from generic parenteral treprostinil and *Winrevair* (cushioned by *RemunityPRO*), and mild Orenitram cannibalization post-FY2027E as once-daily ralinepag scales `[ASSUMPTION]`.",
        "**Unituxin ($225.0M → $280.0M), Adcirca ($18.2M → $0) & Other ($22.5M → $65.0M):** Unituxin compounds steadily at +4%–5%/yr; Adcirca terminates cleanly on December 31, 2026 ($0 FY2027E+); Other includes EVLP growth plus just $25M of nominal initial FY2031E Organ Manufacturing revenue `[ASSUMPTION]`.",
    ]
    for b in rev_assump_bullets:
        add_bullet(doc, b)

    # Disaggregated Product & Geo Revenue Table (FY24A, FY25A, LTM Q3 26A, FY26E..FY31E -> select 7 crisp columns!)
    rev_cols = [4, 5, 6, 7, 8, 9, 10, 12]  # FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY28E, FY29E, FY31E
    rev_hdrs = ["Product / Region ($M)"] + [ws_rev.cell(5, c).value.replace("LTM Q3 2026A", "LTM 3Q26") for c in rev_cols]
    rev_rows = [
        ["Tyvaso DPI"] + [fmt_m(ws_rev.cell(6, c).value) for c in rev_cols],
        ["Nebulized Tyvaso (incl. IPF/PPF)"] + [fmt_m(ws_rev.cell(7, c).value) for c in rev_cols],
        ["Total Tyvaso Franchise"] + [fmt_m(ws_rev.cell(8, c).value) for c in rev_cols],
        ["Remodulin (incl. Remunity)"] + [fmt_m(ws_rev.cell(9, c).value) for c in rev_cols],
        ["Orenitram"] + [fmt_m(ws_rev.cell(10, c).value) for c in rev_cols],
        ["Unituxin"] + [fmt_m(ws_rev.cell(11, c).value) for c in rev_cols],
        ["Ralinepag (Risk-Adjusted)"] + [fmt_m(ws_rev.cell(12, c).value) for c in rev_cols],
        ["Adcirca"] + [fmt_m(ws_rev.cell(13, c).value) for c in rev_cols],
        ["Other (EVLP & Organ Option)"] + [fmt_m(ws_rev.cell(14, c).value) for c in rev_cols],
        ["Total Consolidated Revenue"] + [fmt_m(ws_rev.cell(15, c).value) for c in rev_cols],
        ["  United States"] + [fmt_m(ws_rev.cell(30, c).value) for c in rev_cols],
        ["  Rest of World (ROW)"] + [fmt_m(ws_rev.cell(31, c).value) for c in rev_cols],
        ["  Reconciliation Check (Prod - Geo)"] + [fmt_m(ws_rev.cell(35, c).value) for c in rev_cols],
    ]
    add_styled_table(
        doc, rev_hdrs, rev_rows,
        title="Table 2: Disaggregated Commercial Product & Geographic Revenue Model (Base Case, $M)",
        bold_rows={2, 9, 12}, highlight_rows={9}, font_size=7.6,
        source="UTHR FY2025 10-K (Note 13), Q3 2026 10-Q (Note 11); UTHR_Financial_Model_2026-11-30.xlsx [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Commercial Product Franchise (Stacked Area, FY2022A–FY2031E)", "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; Base Case Revenue Model [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography: United States vs. Rest of World (FY2022A–FY2031E)", "UTHR FY2023 & FY2025 10-K, Q3 2026 10-Q; Base Case Revenue Model [ASSUMPTION].")

    add_heading_bar(doc, "3.3 Profitability, Operating Leverage, Cash Flows & Capital Allocation", level=2)
    add_body(
        doc,
        "Following the one-time FY2026E R&D outlays ($658.6M combined Thymmune IPR&D and Arena ralinepag royalty buyout), UTHR's financial model exhibits powerful structural operating leverage across FY2027E–FY2031E `[ASSUMPTION]`: (1) **Gross Margin** expands from 86.2% (FY2026E) to **88.0% (FY2027E)** and **89.8% (FY2031E)** as 95.4%-GM Nebulized Tyvaso IPF and 0%-royalty ralinepag outpace MannKind-royalty Tyvaso DPI and low-margin Adcirca exits; (2) **Core R&D** stays elevated at **19.5% → 17.8% of revenue** ($701M → $982M) to fully fund *TETON-PPF*, *Tyvaso DPI* IPF, *Treprostinil SMI*, and multi-platform Organ Manufacturing trials; (3) **SG&A (including 100% of embedded SBC; STAP retired Q1 2025)** scales efficiently from **23.5% (FY2027E) to 21.0% (FY2031E)** after front-loaded IPF salesforce hiring; (4) **GAAP EBITDA Margin** rises from **48.1% ($1,729.7M) in FY2027E to 53.9% ($2,974.7M) in FY2031E**; and (5) **CapEx** tapers from **16.0% ($517.9M) in FY2026E** (completing the MN and TX DPF organ facilities) to **6.2% ($342.2M) in FY2031E**, propelling **Levered Free Cash Flow** from **$1,045.8M in FY2027E to $2,113.0M in FY2031E** (38.3% FCF margin) and funding **$6.2B of cumulative FY2027E–FY2031E share repurchases** while still building total liquidity to **$6,870.0M** with **$0 debt**!"
    )

    # Consolidated Income Statement Summary Table
    is_cols = [4, 5, 6, 7, 8, 9, 10, 12]
    is_hdrs = ["GAAP Income Statement ($M)"] + [ws_is.cell(5, c).value.replace("LTM Q3 2026A", "LTM 3Q26") for c in is_cols]
    is_rows = [
        ["Total Revenues"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(10, c).value) for c in is_cols],
        ["  Gross Margin (%)"] + [fmt_p(ws_is.cell(11, c).value) for c in is_cols],
        ["Research & Development (GAAP)"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Selling, General & Admin. (incl. SBC)"] + [fmt_m(ws_is.cell(15, c).value) for c in is_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_m(ws_is.cell(18, c).value) for c in is_cols],
        ["  EBIT Margin (%)"] + [fmt_p(ws_is.cell(19, c).value) for c in is_cols],
        ["Memo: EBITDA (SBC Expensed)"] + [fmt_m(ws_is.cell(20, c).value) for c in is_cols],
        ["  EBITDA Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in is_cols],
        ["  Memo: Embedded SBC (Expensed)"] + [fmt_m(ws_is.cell(23, c).value) for c in is_cols],
        ["Total Other Income / (Expense), Net"] + [fmt_m(ws_is.cell(27, c).value) for c in is_cols],
        ["Income Before Taxes (EBT)"] + [fmt_m(ws_is.cell(28, c).value) for c in is_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(29, c).value) for c in is_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(31, c).value) for c in is_cols],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{float(ws_is.cell(34, c).value):.1f}" for c in is_cols],
        ["Diluted EPS (GAAP, $)"] + [fmt_px(ws_is.cell(36, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        title="Table 3: Consolidated GAAP Income Statement (FY2024A–FY2031E, Base Case)",
        bold_rows={0, 2, 6, 8, 14, 16}, highlight_rows={6, 14, 16}, font_size=7.4,
        source="UTHR FY2025 10-K, Q3 2026 10-Q; UTHR_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION]."
    )

    add_chart(doc, "chart_08_gross_and_ebit_margin_trajectory.png", "Figure 8 - Margin Trajectory: Gross, EBITDA & GAAP EBIT Margins (FY2022A–FY2031E)", "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_09_ebitda_and_net_income.png", "Figure 9 - Profitability Expansion: GAAP EBITDA & Net Income (FY2022A–FY2031E)", "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_11_rd_and_sga_intensity.png", "Figure 11 - Operating Expense Intensity & Leverage: R&D and SG&A (% of Revenue)", "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION].")
    add_chart(doc, "chart_10_fcf_and_capex_intensity.png", "Figure 10 - Cash Flow Generation: CFO, CapEx & Levered FCF (FY2022A–FY2031E)", "UTHR SEC Filings; Base Case Cash Flow Statement [ASSUMPTION].")
    add_chart(doc, "chart_12_cash_fortress_and_liquidity.png", "Figure 12 - Balance Sheet Fortress: Total Liquidity vs. Gross Debt (FY2022A–FY2031E)", "UTHR SEC Filings; Base Case Balance Sheet [ASSUMPTION].")
    add_chart(doc, "chart_13_buybacks_and_diluted_shares.png", "Figure 13 - Capital Allocation: Aggressive ASRs & Diluted Share Count Contraction", "UTHR FY2025 10-K, Q3 2026 10-Q (Note 9), Oct 22, 2026 Form 8-K; Base Case [ASSUMPTION].")
    add_chart(doc, "chart_19_diluted_eps_trajectory.png", "Figure 19 - GAAP Diluted EPS Compounding Driven by IPF Ramp & Share Buybacks", "UTHR SEC Filings; Base Case Income Statement [ASSUMPTION].")

    add_heading_bar(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body(
        doc,
        "Our workbook features a single global `Case` toggle (`Scenarios!B4`) verified across Bear (`Case=1`), Base (`Case=2`), and Bull (`Case=3`) with exact `$0.00` Balance Sheet checks, `$0.00` Cash Flow tie-outs, and `$0.00` Product-vs.-Geography revenue reconciliations in all three states. Weighting Bear (20%), Base (60%), and Bull (20%) produces a probability-weighted expected value of **$712.97/share** (+19.3%), corroborating our **$705.00** 12-month price target:"
    )
    sc_rows = []
    for r in [57, 58, 59, 60]:
        sc_rows.append([
            str(ws_sc.cell(r, 1).value),
            fmt_p(ws_sc.cell(r, 2).value, 0),
            fmt_p(ws_sc.cell(r, 3).value, 1),
            fmt_m(ws_sc.cell(r, 4).value),
            fmt_m(ws_sc.cell(r, 5).value),
            fmt_p(ws_sc.cell(r, 6).value, 1),
            fmt_px(ws_sc.cell(r, 7).value),
            fmt_px(ws_sc.cell(r, 8).value),
        ])
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E Rev", "FY31E EBITDA", "EBITDA Mgn", "DCF Price", "Wtd. Value"],
        sc_rows,
        title="Table 4: Bear / Base / Bull Scenario Comparison & Probability-Weighted Valuation [ASSUMPTION]",
        bold_rows={1, 3}, highlight_rows={3}, font_size=8.0,
        source="UTHR_Financial_Model_2026-11-30.xlsx (Scenarios tab; all three cases verified at $0.00 BS & CF balance)."
    )
    add_chart(doc, "chart_14_bear_base_bull_revenue.png", "Figure 14 - Scenario Analysis: Bear / Base / Bull Revenue Projections (FY2026E–FY2031E)", "UTHR_Financial_Model_2026-11-30.xlsx (Revenue Model & Scenarios tabs) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS", level=1)
    add_body(
        doc,
        "We derive our **$705.00 12-month Price Target** (+17.9% upside; **Buy** rating) using a **60% DCF (Perpetuity Growth) / 40% Trading Comparables (FY2027E EV/EBITDA)** blend, cross-checked against DCF Exit Multiple valuation ($785.05), Ex-Cash Forward P/E ($544.98), and probability-weighted scenarios ($712.97). Precedent M&A transactions are assigned **0% weight** given UTHR's Delaware Public Benefit Corporation governance and founder control, making a near-term strategic takeover unlikely."
    )

    # 4.1 WACC Table
    add_heading_bar(doc, "4.1 WACC Build (Gross-Capitalization Basis)", level=2)
    add_body(
        doc,
        "Consistent with institutional best practice, we compute WACC strictly on **gross capitalization (`E + D + P`)** rather than Net Debt / EV. With `$0.0M` total gross debt (undrawn $2.5B 2025 Credit Agreement; ASC 842 operating lease liabilities excluded because lease rent is expensed in UFCF) and `$0.0M` preferred stock, Equity Weight is **100.00%** and **WACC = Cost of Equity (`Ke`) = 8.63%** (`4.94%` 10-year U.S. Treasury yield on 2026-11-27 + `0.6714` Blume-adjusted 5-year monthly beta × `5.50%` US ERP)."
    )
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury ^TNX, 2026-11-27)", "4.94%", "Yahoo Finance ^TNX close 4.936%"],
        ["Levered Equity Beta (Blume-Adjusted 5Y Monthly)", "0.6714", "Raw 60M beta 0.5072 vs. S&P 500 (market_data.json)"],
        ["Equity Risk Premium (US Implied)", "5.50%", "Institutional US ERP (Damodaran) [ASSUMPTION]"],
        ["Cost of Equity (CAPM = Rf + β × ERP)", "8.63%", "4.94% + 0.6714 × 5.50% = 8.6327%"],
        ["Pre-Tax / After-Tax Cost of Debt (t = 22.0%)", "5.94% / 4.63%", "Rf + 100 bps IG spread; 0.0% weight ($0 gross debt)"],
        ["Capital Weights (Equity / Debt / Preferred)", "100.0% / 0.0% / 0.0%", "Gross Cap $27,378.5M Equity + $0.0M Debt + $0.0M Pref"],
        ["Weighted Average Cost of Capital (WACC)", "8.63%", "Single source of WACC linked live to DCF!C21"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Methodology"], wacc_rows,
        title="Table 5: Weighted Average Cost of Capital (WACC) Build",
        bold_rows={3, 6}, highlight_rows={6}, font_size=8.2, col_widths=[2.7, 1.3, 3.1],
        source="UTHR_Financial_Model_2026-11-30.xlsx (WACC tab); Yahoo Finance (2026-11-27); Q3 2026 Form 10-Q."
    )

    # 4.2 DCF Build & Bridge
    add_heading_bar(doc, "4.2 Five-Year Discounted Cash Flow (DCF) Model (FY2027E–FY2031E)", level=2)
    add_body(
        doc,
        "Explicit annual UFCFs across **FY2027E–FY2031E** are discounted using the **mid-year convention (`t = 0.5, 1.5, 2.5, 3.5, 4.5`)**, with Stock-Based Compensation **strictly expensed** in GAAP EBIT and 100% of Organ Manufacturing R&D and CapEx deducted. Perpetuity Terminal Value (`g = 2.50%`) is discounted consistently at mid-year `(1 + WACC)^4.5`, whereas our **13.5x Exit Multiple cross-check** is discounted strictly at end-of-year `(1 + WACC)^5.0`. **Terminal Value Concentration Disclosure:** Terminal Value represents **79.6% of Base Enterprise Value** (above the 50%–70% mature-company benchmark), reflecting the multi-year TETON IPF/PPF and ralinepag ramp plus front-loaded organ manufacturing reinvestment rather than aggressive terminal assumptions—evidenced by a conservative **11.6x implied FY2031E exit EV/EBITDA** (30% below the 16.7x peer median)."
    )
    dcf_hdrs = ["Base DCF UFCF Schedule ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    dcf_rows = [
        ["Revenue"] + [fmt_m(ws_dc.cell(26, c).value) for c in range(3, 8)],
        ["Gross Profit"] + [fmt_m(ws_dc.cell(27, c).value) for c in range(3, 8)],
        ["Operating Income (GAAP EBIT, SBC Expensed)"] + [fmt_m(ws_dc.cell(30, c).value) for c in range(3, 8)],
        ["Less: Cash Taxes on EBIT (22.0%)"] + [fmt_m(-float(ws_dc.cell(31, c).value)) for c in range(3, 8)],
        ["NOPAT"] + [fmt_m(ws_dc.cell(32, c).value) for c in range(3, 8)],
        ["Plus: Depreciation & Amortization"] + [fmt_m(ws_dc.cell(33, c).value) for c in range(3, 8)],
        ["Less: Capital Expenditures"] + [fmt_m(-float(ws_dc.cell(35, c).value)) for c in range(3, 8)],
        ["Less: Change in Net Working Capital (8.0% ΔRev)"] + [fmt_m(-float(ws_dc.cell(36, c).value)) for c in range(3, 8)],
        ["Unlevered Free Cash Flow (UFCF)"] + [fmt_m(ws_dc.cell(37, c).value) for c in range(3, 8)],
        ["Mid-Year Discount Period (t)"] + [f"{float(ws_dc.cell(38, c).value):.1f}" for c in range(3, 8)],
        ["PV of Unlevered FCF (WACC 8.63%)"] + [fmt_m(ws_dc.cell(40, c).value) for c in range(3, 8)],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        title="Table 6: Base Case 5-Year Unlevered Free Cash Flow Schedule ($M) [ASSUMPTION]",
        bold_rows={0, 2, 4, 8, 10}, highlight_rows={8, 10}, font_size=8.0,
        source="UTHR_Financial_Model_2026-11-30.xlsx (DCF tab); linked live to 3-statement model."
    )

    # Enterprise-to-Equity Bridge Table
    bridge_rows = [
        ["Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", fmt_m(ws_dc["C47"].value), fmt_px(float(ws_dc["C47"].value) / dil_sh), "20.4% of Implied EV"],
        ["PV of Perpetuity Terminal Value (g = 2.50%, t = 4.5)", fmt_m(ws_dc["C48"].value), fmt_px(float(ws_dc["C48"].value) / dil_sh), "79.6% of EV; Implied Exit = 11.6x FY31E EBITDA"],
        ["Implied Enterprise Value (Perpetuity Growth)", fmt_m(ws_dc["C49"].value), fmt_px(float(ws_dc["C49"].value) / dil_sh), "16.6x FY27E EBITDA vs. 16.7x Peer Median"],
        ["Less: Total Gross Debt / Preferred / NCI", "$0.0", "$0.00", "Q3 2026 10-Q BS: $0 Debt, $0 Pref, $0 NCI"],
        ["Plus: Cash & Marketable Securities (Curr. + NC AFS)", fmt_m(ws_dc["C53"].value), fmt_px(float(ws_dc["C53"].value) / dil_sh), "$1,188.9M Cash + $879.0M Curr + $1,467.8M NC AFS"],
        ["Plus: Non-Operating Equity Investments", "$0.0", "$0.00", "Conservatively excludes $90.1M private stakes"],
        ["Implied Equity Value", fmt_m(ws_dc["C55"].value), fmt_px(dcf_perp), f"Divided by {dil_sh:.3f}M TSM Fully Diluted Shares"],
        ["Base DCF Implied Share Price (Perpetuity Growth)", "—", fmt_px(dcf_perp), f"{(dcf_perp/spot-1)*100:+.1f}% vs. Spot ${spot:,.2f} (Exit Cross-Check: {fmt_px(dcf_exit)})"],
    ]
    add_styled_table(
        doc, ["DCF Valuation Bridge Component", "Total ($M)", "Per Share ($)", "Notes / Cross-Check"], bridge_rows,
        title="Table 7: Base Case DCF Enterprise-to-Equity Valuation Bridge",
        bold_rows={2, 6, 7}, highlight_rows={7}, font_size=8.0, col_widths=[2.45, 1.05, 0.95, 2.65],
        source="UTHR_Financial_Model_2026-11-30.xlsx (DCF tab); Q3 2026 Form 10-Q."
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 21 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall", "UTHR_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION].")

    # 5x5 DCF Sensitivity Table & Heatmap
    sens_hdrs = ["WACC \\ Terminal g"] + [fmt_p(ws_dc.cell(72, c).value, 2) for c in range(3, 8)]
    sens_rows = []
    for r in range(73, 78):
        sens_rows.append([fmt_p(ws_dc.cell(r, 2).value, 2)] + [fmt_px(ws_dc.cell(r, c).value) for c in range(3, 8)])
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        title="Table 8: Live-Formula 5×5 DCF Sensitivity Matrix — Implied Share Price ($/sh, Base Center = $705.21)",
        bold_rows={2}, highlight_rows={2}, font_size=8.2,
        source="UTHR_Financial_Model_2026-11-30.xlsx (DCF tab, rows 72-77; live SUMPRODUCT formulas, zero What-If Data Tables)."
    )
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 20 - DCF 5×5 Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)", "UTHR_Financial_Model_2026-11-30.xlsx (DCF tab) [ASSUMPTION].", width_inches=5.4)

    # 4.3 Comparable Companies Table & Charts
    add_heading_bar(doc, "4.3 Comparable Company Analysis (9 Synchronized Biopharma Peers)", level=2)
    add_body(
        doc,
        "We compare UTHR against nine profitable rare-disease and large-cap biopharmaceutical peers (`VRTX`, `REGN`, `INCY`, `BMRN`, `ALNY`, `EXEL`, `GILD`, `AMGN`, `BIIB`), all anchored to **November 27, 2026 closing prices**. UTHR's FY2027E EBITDA margin (**48.1%**) leads the entire peer group (median 33.9%, max 47.3%) and its 5-year revenue CAGR (**11.3%**) tracks the peer median (11.8%) with zero financial leverage—yet UTHR trades at just **13.8x FY2027E EV/EBITDA** vs. the **16.7x peer median**. Applying 15.3x (25th) / 16.7x (Median) / 19.4x (75th) to FY2027E EBITDA ($1,729.7M) plus $3,535.7M net cash yields **$654.20 / $707.42 / $810.95 per share**."
    )
    comp_hdrs = ["Company", "Price", "EV ($M)", "Rev Gr", "Gross Mgn", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22, 23]:
        nm = str(ws_co.cell(r, 1).value)
        px_v = ws_co.cell(r, 2).value
        ev_v = ws_co.cell(r, 7).value
        comp_rows.append([
            nm.replace("United Therapeutics (UTHR)", "UTHR"),
            fmt_px(px_v) if isinstance(px_v, (int, float)) else "—",
            fmt_m(ev_v, 0) if isinstance(ev_v, (int, float)) else "—",
            fmt_p(ws_co.cell(r, 9).value),
            fmt_p(ws_co.cell(r, 10).value),
            fmt_p(ws_co.cell(r, 12).value),
            fmt_x(ws_co.cell(r, 13).value),
            fmt_x(ws_co.cell(r, 14).value),
            fmt_x(ws_co.cell(r, 15).value),
        ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        title="Table 9: Biopharmaceutical Comparable Company Analysis (2026-11-27 Closing Prices)",
        bold_rows={11, 14, 15}, highlight_rows={11, 15}, font_size=7.4,
        source="UTHR_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance 2026-11-27 close. ARGX excluded due to EUR/USD EV distortion."
    )

    add_chart(doc, "chart_30_comps_margin_vs_multiple_scatter.png", "Figure 22 - Peer Valuation Positioning: EBITDA Margin vs. EV/EBITDA Multiple", "UTHR_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance 2026-11-27.")
    add_chart(doc, "chart_31_peer_multiples_comparison.png", "Figure 23 - Biopharmaceutical Peer Multiples: EV/EBITDA & Forward P/E vs. UTHR", "UTHR_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); Yahoo Finance 2026-11-27.")

    # 4.4 Valuation Summary & Football Field
    add_heading_bar(doc, "4.4 Valuation Reconciliation, Football Field & 12-Month Target Price", level=2)
    vs_rows = []
    for r in range(24, 30):
        vs_rows.append([
            str(ws_va.cell(r, 1).value),
            fmt_px(ws_va.cell(r, 2).value),
            fmt_px(ws_va.cell(r, 3).value),
            fmt_px(ws_va.cell(r, 4).value),
            fmt_p(ws_va.cell(r, 5).value, 0),
            f"{float(ws_va.cell(r, 6).value)*100:+.1f}%",
            fmt_px(ws_va.cell(r, 7).value),
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low", "Base", "High", "Weight", "Base Upside", "Weighted"],
        vs_rows,
        title="Table 10: Valuation Methodology Reconciliation & Blended 12M Target ($705.00 Rounded, BUY)",
        bold_rows={0, 1, 5}, highlight_rows={5}, font_size=7.8,
        source="UTHR_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); Yahoo Finance 2026-11-27 close ($597.72)."
    )
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 24 - United Therapeutics (UTHR) Valuation Football Field Summary", "UTHR_Financial_Model_2026-11-30.xlsx (Valuation Summary, DCF, Comps, Scenarios); Yahoo Finance 2026-11-27.")

    add_heading_bar(doc, "4.5 Key Catalysts & Downside Risks to Target Price", level=2)
    cat_bullets = [
        "**February 2027 — FY2026 Earnings & Capital Return Update:** Final September 2026 ASR share settlement, initial execution pace under the October 2026 $2.0B share repurchase authorization, and first full-quarter read on Tyvaso DPI PH-ILD share recovery post-Liquidia settlement.",
        "**April 26, 2027 — Nebulized Tyvaso IPF sNDA FDA PDUFA Date:** Binary regulatory catalyst unlocking ~100,000 U.S. IPF patients at 95%+ gross margin, followed four days later (April 30, 2027) by Liquidia's final $72.7M cash settlement installment.",
        "**June 24, 2027 — Ralinepag PAH NDA FDA PDUFA Date:** Key clarity on ScinoPharm Taiwan cGMP OAI remediation vs. CRL timeline for once-daily oral ralinepag (zero royalties post-$525M Arena buyout).",
        "**2H 2027 — TETON-PPF Phase 3 Topline Data (n=754) & Organ Manufacturing Updates:** Readout unlocking ~200,000 U.S. PPF patients alongside EMA IPF decision and human clinical graft-survival updates across *EXPAND* (*UKidney*), *EXTEND* (*UThymoKidney*), *EXPRESS* (*UHeart*), and *miroliverELAP* Phase 2.",
    ]
    for cb in cat_bullets:
        add_bullet(doc, cb, symbol="▸ ")

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (CF & BS)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: EXTENDED FINANCIAL MODEL STATEMENTS", level=1)
    ext_cols = [4, 5, 6, 7, 8, 9, 10, 12]
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value.replace("LTM Q3 2026A", "LTM 3Q26") for c in ext_cols]
    cf_rows = [
        ["Net Income (GAAP)"] + [fmt_m(ws_cf.cell(7, c).value) for c in ext_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(8, c).value) for c in ext_cols],
        ["Share-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in ext_cols],
        ["Deferred Taxes, Working Capital & Other"] + [fmt_m(sum(float(ws_cf.cell(r, c).value or 0) for r in range(10, 15))) for c in ext_cols],
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(15, c).value) for c in ext_cols],
        ["Capital Expenditures (PP&E)"] + [fmt_m(ws_cf.cell(16, c).value) for c in ext_cols],
        ["Net Marketable Inv. & Other CFI"] + [fmt_m(float(ws_cf.cell(17, c).value or 0) + float(ws_cf.cell(18, c).value or 0)) for c in ext_cols],
        ["Cash Flow from Investing (CFI)"] + [fmt_m(ws_cf.cell(19, c).value) for c in ext_cols],
        ["Share Repurchases (ASRs / 10b5-1)"] + [fmt_m(ws_cf.cell(21, c).value) for c in ext_cols],
        ["Debt & Option / ESPP Financing, Net"] + [fmt_m(float(ws_cf.cell(22, c).value or 0) + float(ws_cf.cell(23, c).value or 0)) for c in ext_cols],
        ["Cash Flow from Financing (CFF)"] + [fmt_m(ws_cf.cell(24, c).value) for c in ext_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(ws_cf.cell(27, c).value) for c in ext_cols],
        ["Cash Tie-Out Check (CF - BS = $0.00)"] + [fmt_m(ws_cf.cell(28, c).value) for c in ext_cols],
        ["Memo: Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(29, c).value) for c in ext_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        title="Table A1: Consolidated Cash Flow Statement (FY2024A–FY2031E, Base Case)",
        bold_rows={4, 7, 10, 11, 13}, highlight_rows={4, 11, 13}, font_size=7.4,
        source="UTHR FY2025 10-K, Q3 2026 10-Q; UTHR_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION]."
    )

    bs_hdrs = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in ext_cols]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_m(ws_bs.cell(7, c).value) for c in ext_cols],
        ["Marketable Investments (Current)"] + [fmt_m(ws_bs.cell(8, c).value) for c in ext_cols],
        ["Accounts Receivable & Inventories"] + [fmt_m(float(ws_bs.cell(9, c).value or 0) + float(ws_bs.cell(10, c).value or 0)) for c in ext_cols],
        ["Total Current Assets"] + [fmt_m(ws_bs.cell(12, c).value) for c in ext_cols],
        ["Marketable Investments (Non-Current)"] + [fmt_m(ws_bs.cell(13, c).value) for c in ext_cols],
        ["Property, Plant & Equipment, Net"] + [fmt_m(ws_bs.cell(14, c).value) for c in ext_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(19, c).value) for c in ext_cols],
        ["Total Current Liabilities"] + [fmt_m(ws_bs.cell(24, c).value) for c in ext_cols],
        ["Total Gross Debt (Current + Non-Current)"] + [fmt_m(ws_bs.cell(38, c).value) for c in ext_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(28, c).value) for c in ext_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in ext_cols],
        ["Total Liabilities & Stockholders' Equity"] + [fmt_m(ws_bs.cell(35, c).value) for c in ext_cols],
        ["Balance Sheet Check (Assets - L&E = $0.00)"] + [fmt_m(ws_bs.cell(36, c).value) for c in ext_cols],
        ["Memo: Total Cash & Marketable Securities"] + [fmt_m(ws_bs.cell(37, c).value) for c in ext_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        title="Table A2: Consolidated Balance Sheet Summary (FY2024A–FY2031E, Base Case)",
        bold_rows={3, 6, 9, 10, 11, 12, 13}, highlight_rows={6, 11, 13}, font_size=7.4,
        source="UTHR FY2025 10-K, Q3 2026 10-Q; UTHR_Financial_Model_2026-11-30.xlsx (Balance Sheet tab) [ASSUMPTION]."
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE SEC HYPERLINKS ONLY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sec_url = "https://www.sec.gov/edgar/browse/?CIK=0001082554"
    refs = [
        ("United Therapeutics FY2025 Form 10-K (filed February 25, 2026)", sec_url, " — Audited FY2023–FY2025 statements, Note 13 segment/product gross margins, patents, human capital, PBC disclosures."),
        ("United Therapeutics Q3 2026 Form 10-Q (filed November 4, 2026)", sec_url, " — Unaudited 3M/9M 2026 financials, Note 9 share repurchases/options/RSUs, Note 12 Liquidia settlement, Note 13 Thymmune IPR&D, Note 14 Arena $525M buyout, TETON & Ralinepag MD&A."),
        ("United Therapeutics FY2024 & FY2023 Form 10-K (filed Feb 2025 & Feb 21, 2024)", sec_url, " — Historical FY2021–FY2023 audited financial statements and product/geographic revenue splits."),
        ("United Therapeutics 2026 DEF 14A Proxy Statement (filed April 2026)", sec_url, " — Executive biographies, compensation milestones, PBC governance, and beneficial ownership as of April 10, 2026."),
        ("United Therapeutics Form 8-K Filings (October 22, 2026 & November 4, 2026)", sec_url, " — $2.0B Share Repurchase Program authorization and Q3 2026 financial results press release (Ex. 99.1)."),
        ("SEC EDGAR Company Facts XBRL API (CIK 0001082554)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001082554.json", " — Machine-readable GAAP financial verification reconciled 100% against Excel model historicals."),
    ]
    for title_r, url_r, desc_r in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(3)
        r_bul = p.add_run("• ")
        r_bul.font.name = "Calibri"; r_bul.font.size = Pt(9.0); r_bul.font.bold = True; r_bul.font.color.rgb = NAVY_RGB
        add_hyperlink(p, title_r, url_r)
        r_d = p.add_run(desc_r)
        r_d.font.name = "Calibri"; r_d.font.size = Pt(9.0); r_d.font.color.rgb = DARK_RGB

    add_body(
        doc,
        "**Market Data & Clinical Literature:** Daily closing prices, 52-week ranges, 60-month beta calculation, 10-year U.S. Treasury yields (`^TNX`), and peer metrics sourced from Yahoo Finance (`market_data.json`, anchored November 27, 2026). Clinical trial publications (*TETON-2* in *NEJM* March 2026; *TETON-1* & integrated analysis in *NEJM* May 2026) and Aon Life Sciences Turnover Study (December 2025) cited directly from UTHR SEC filings."
    )

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been independently reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or published in its current draft form.",
        "**Not Investment Advice:** This research draft is provided solely for internal analytical evaluation and does not constitute personalized investment advice, a recommendation, a solicitation, or an offer to buy or sell any security, financial instrument, or investment strategy.",
        "**Data, Assumptions & Methodology Disclosure:** All historical financial figures are sourced from primary public SEC filings cited herein and verified deterministically against SEC EDGAR XBRL data. Forward financial projections, scenario weights, risk-adjusted pipeline ramps, and valuation multiples represent illustrative analyst estimates tagged [ASSUMPTION] subject to human analyst review and modification. Stock-Based Compensation (SBC) is strictly expensed in GAAP EBIT and Unlevered Free Cash Flow. Any unverified data point is explicitly tagged [UNSOURCED].",
        "**Rating System Definition:** Standardized 12-month expected total return scale: **Buy** (>= +15.0% expected return), **Hold** (-10.0% to +15.0%), **Sell** (<= -10.0%).",
    ]
    for d in disclaimers:
        add_body(doc, d, space_after=4.0, font_size=8.8)

    sign_rows = [
        ["Lead Analyst Review", "[ANALYST NAME — REVIEW REQUIRED]", "Pending"],
        ["Supervisory Analyst Sign-Off", "[SUPERVISORY REVIEW — PENDING]", "Pending"],
        ["Draft Preparation Date / Market Anchor", "November 30, 2026 / November 27, 2026", "Internal Draft"],
    ]
    add_styled_table(
        doc, ["Review Gate", "Assigned Reviewer / Placeholder", "Status"], sign_rows,
        title="Internal Analyst Review & Compliance Sign-Off Block", font_size=8.5, col_widths=[2.2, 3.4, 1.5]
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX report at {OUT_DOCX}")


if __name__ == "__main__":
    main()
