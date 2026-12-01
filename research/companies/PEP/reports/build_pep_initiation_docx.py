#!/usr/bin/env python3
"""Programmatic Task 5 DOCX Assembly for PepsiCo, Inc. (NASDAQ: PEP) Initiating Coverage Report.

Generates: research/companies/PEP/reports/PEP_Initiation_Report_2026-11-30.docx
Integrates:
  - Task 1: PEP_Research_Document_2026-11-30.md (clean native Word conversion, zero raw markdown)
  - Task 2 & 3: PEP_Financial_Model_2026-11-30.xlsx (data_only=True cached values) & PEP_Valuation_Analysis_2026-11-30.md
  - Living Thesis: thesis.md
  - Task 4: All 22 300 DPI PNG charts embedded inline at <= 6.0" width
  - Mandatory Appendices: Extended Tables, Clickable Hyperlink Data Sources, and Disclosures & Important Disclaimers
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

REPO_ROOT = Path(__file__).resolve().parents[4]
PEP_DIR = REPO_ROOT / "research" / "companies" / "PEP"
MODEL_PATH = PEP_DIR / "models" / "PEP_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = PEP_DIR / "reports" / "PEP_Research_Document_2026-11-30.md"
VALUATION_MD = PEP_DIR / "reports" / "PEP_Valuation_Analysis_2026-11-30.md"
THESIS_MD = PEP_DIR / "thesis.md"
CHARTS_DIR = PEP_DIR / "reports" / "charts"
OUT_DOCX = PEP_DIR / "reports" / "PEP_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ALT_ROW_HEX = "F7F9FC"
RED_BANNER_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x35)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80) -> None:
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
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Calibri")
    r_fonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, italic: bool = False) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly without leaving any raw markdown characters."""
    # Strip backticks first (clean financial prose)
    clean = text.replace("`", "")
    # Split on **bold** segments
    tokens = re.split(r"(\*\*.*?\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            inner = tok[2:-2].replace("*", "")
            r = p.add_run(inner)
            r.bold = True
            r.italic = italic
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold text
            subtoks = re.split(r"(\*[^*]+\*)", tok)
            for st in subtoks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.italic = True
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(st.replace("**", "").replace("__", ""))
                    r.italic = italic
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.color.rgb = base_color


def add_heading_styled(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading(text.replace("**", "").replace("`", ""), level=level)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(14 if level == 1 else (11.5 if level == 2 else 10.5))
        r.bold = True


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5, italic: bool = False) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=size, italic=italic)


def add_bullet_p(doc: Document, text: str, bullet_char: str = "• ", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.10
    r_b = p.add_run(bullet_char)
    r_b.bold = True
    r_b.font.name = "Calibri"
    r_b.font.size = Pt(size)
    r_b.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_aligns: list[str] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        align = col_aligns[j] if col_aligns else ("left" if j == 0 else "right")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align == "left" else (WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.RIGHT)
        r = p.add_run(str(h).replace("**", "").replace("`", ""))
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, row_vals in enumerate(rows):
        tr = tbl.rows[i + 1]
        tr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        is_hl = i in highlight_rows
        is_bold = is_hl or (i in bold_rows)
        bg = TOTAL_HEX if is_hl else (ALT_ROW_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = tr.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            align = col_aligns[j] if col_aligns else ("left" if j == 0 else "right")
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if align == "left" else (WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.RIGHT)
            txt = str(val).replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(txt)
            r.bold = is_bold
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r_c = cap_p.add_run(caption)
    r_c.bold = True
    r_c.font.name = "Calibri"
    r_c.font.size = Pt(9.5)
    r_c.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(1)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    r_s = src_p.add_run(f"Source: {source}")
    r_s.italic = True
    r_s.font.name = "Calibri"
    r_s.font.size = Pt(8.0)
    r_s.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown file by ## headings into clean line lists."""
    sections: dict[str, list[str]] = {}
    curr = "_HEADER"
    sections[curr] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            curr = line[3:].strip()
            sections[curr] = []
        else:
            sections[curr].append(line)
    return sections


def render_md_block(doc: Document, lines: list[str]) -> None:
    """Convert markdown lines (### headings, paragraphs, bullets, pipe tables) cleanly to Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("#### "):
            add_heading_styled(doc, line[5:].strip(), level=3)
            i += 1
        elif line.startswith("### "):
            add_heading_styled(doc, line[4:].strip(), level=2)
            i += 1
        elif line.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|"):
            # Markdown pipe table
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                rows = []
                bold_r = set()
                hl_r = set()
                for row_l in tbl_lines[2:]:
                    cells = [c.strip() for c in row_l.strip("|").split("|")]
                    if len(cells) < len(headers):
                        cells += [""] * (len(headers) - len(cells))
                    cells = cells[:len(headers)]
                    if "**" in cells[0]:
                        if any(k in cells[0].lower() for k in ("total", "blended", "median", "prob", "consolidated", "pepsico (pep")):
                            hl_r.add(len(rows))
                        else:
                            bold_r.add(len(rows))
                    rows.append(cells)
                aligns = ["left"] + ["right" if j < len(headers) - 1 or not any(w in headers[j].lower() for w in ("role", "notes", "basis", "strength", "vulnerab", "source", "watch", "driver")) else "left" for j in range(1, len(headers))]
                add_styled_table(doc, headers, rows, col_aligns=aligns, bold_rows=bold_r, highlight_rows=hl_r, font_size=7.6 if len(headers) >= 8 else 8.0)
        elif re.match(r"^[-*•]\s+", line):
            add_bullet_p(doc, re.sub(r"^[-*•]\s+", "", line))
            i += 1
        elif re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.\s+)(.*)", line)
            add_bullet_p(doc, m.group(2), bullet_char=m.group(1))
            i += 1
        elif line.startswith("*") and line.endswith("*") and not line.startswith("**"):
            add_body_p(doc, line.strip("*"), size=8.2, italic=True, space_after=4.0)
            i += 1
        else:
            add_body_p(doc, line)
            i += 1


def fmt_m(v: float | None, decimals: int = 0) -> str:
    if v is None:
        return "—"
    if decimals == 0:
        return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"
    return f"({abs(v):,.{decimals}f})" if v < 0 else f"{v:,.{decimals}f}"


def fmt_pct(v: float | None, d: int = 1) -> str:
    if v is None:
        return "—"
    return f"{v*100:.{d}f}%"


def fmt_eps(v: float | None) -> str:
    if v is None:
        return "—"
    return f"${v:.2f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure page margins (0.70" L/R -> 7.1" usable width; charts capped <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("PepsiCo, Inc. (NASDAQ: PEP) — Initiating Coverage | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = MUTED_RGB

        # Footer with DRAFT notice + Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.8)
        r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(7.8)
        r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # Default Normal style = Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE SUMMARY (Dense Institutional Front Page)
    # =========================================================================
    # Draft Warning Strip
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    set_cell_bg(dc, RED_BANNER_HEX)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  REVIEWER: [ANALYST NAME — REVIEW REQUIRED]")
    dr.bold = True
    dr.font.name = "Calibri"
    dr.font.size = Pt(8.2)
    dr.font.color.rgb = RED_RGB

    # Navy Title Banner
    banner_tbl = doc.add_table(rows=1, cols=2)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = banner_tbl.rows[0].cells
    set_cell_bg(c0, NAVY_HEX)
    set_cell_bg(c1, NAVY_HEX)
    set_cell_margins(c0, top=75, bottom=75, left=100, right=60)
    set_cell_margins(c1, top=75, bottom=75, left=60, right=100)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n")
    r0a.bold = True
    r0a.font.name = "Calibri"
    r0a.font.size = Pt(9.5)
    r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("PepsiCo, Inc. (NASDAQ: PEP)")
    r0b.bold = True
    r0b.font.name = "Calibri"
    r0b.font.size = Pt(17.5)
    r0b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p0_sub = c0.add_paragraph()
    p0_sub.paragraph_format.space_after = Pt(0)
    r0c = p0_sub.add_run("Consumer Staples — Global Beverages & Convenient Foods  |  SEC CIK: 0000077476")
    r0c.font.name = "Calibri"
    r0c.font.size = Pt(8.5)
    r0c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    rating_s = str(ws_val["B6"].value)
    tgt_rnd = float(ws_val["B7"].value)
    curr_p = float(ws_dcf["C9"].value)
    px_ret = float(ws_val["B9"].value) * 100
    tot_ret = float(ws_val["B10"].value) * 100
    r1a = p1.add_run(f"RATING: {rating_s.upper()}\n")
    r1a.bold = True
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(14.5)
    r1a.font.color.rgb = RGBColor(0x92, 0xD0, 0x50)
    r1b = p1.add_run(f"12M Target Price: ${tgt_rnd:.2f}  ({px_ret:+.1f}% Price / {tot_ret:+.1f}% Total)\n")
    r1b.bold = True
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(9.5)
    r1b.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r1c = p1.add_run(f"Current Price (2026-11-27 Close): ${curr_p:.2f}  |  Report Date: 2026-11-30")
    r1c.font.name = "Calibri"
    r1c.font.size = Pt(8.2)
    r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Snapshot KPI Strip
    kpi_hdr = ["Price (11/27/26)", "12M Target", "52W Range", "Mkt Cap (Dil.)", "Enterprise Value", "Div. Yield", "WACC / g / Exit"]
    kpi_row = [[
        f"${curr_p:.2f}",
        f"${tgt_rnd:.2f} ({rating_s})",
        "$123.47 – $171.48",
        f"${ws_dcf['C12'].value/1000:.1f}B",
        f"${ws_dcf['C18'].value/1000:.1f}B",
        f"{ws_val['D9'].value*100:.2f}% ($5.92)",
        f"{ws_wacc['C30'].value*100:.2f}% / 2.50% / 13.5x",
    ]]
    add_styled_table(doc, kpi_hdr, kpi_row, col_aligns=["center"]*7, bold_rows={0}, font_size=7.8)

    # Headline Call & 4 Quantified Square Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(1)
    p_hook.paragraph_format.space_after = Pt(4)
    r_hk = p_hook.add_run("Discounted Dividend King at an Inflection Point: PFNA Volume Turn, International Compounding & CapEx Normalization Drive Buy ($176 Target)")
    r_hk.bold = True
    r_hk.font.name = "Calibri"
    r_hk.font.size = Pt(10.5)
    r_hk.font.color.rgb = NAVY_RGB

    add_bullet_p(doc, "**Initiate at Buy with $176.00 12M Target (+21.7% Price / +25.8% Total Return):** At $144.60, PEP trades at 12.6x LTM EV/EBITDA and 17.5x FY26E Core P/E—a 2.2x discount to global peers (14.8x median) and 13.1x below KO (25.6x)—with a 54-year Dividend King 4.09% yield. Blended valuation (50% EOY DCF Perp $183.14 / 25% Exit $174.73 / 25% Comps $163.63) yields $176.16 ($176.00 rounded; Bear $122.39 / Bull $227.26).", bullet_char="■ ", size=8.1)
    add_bullet_p(doc, "**PFNA Affordability Reset Re-Ignites Savory Snacks Volume (+1% in 9M FY26):** Deliberate price-pack architecture (PPA) and -1% net pricing flipped North American convenient foods volume positive while Q3 FY26 revenue grew +5.6% (FY26E guidance raised to ~+6%, $99.8B modeled). Siete Foods ($1.2B) DSD scaling and Quaker stabilization position PFNA for +2.2%–3.0% steady growth [ASSUMPTION].", bullet_char="■ ", size=8.1)
    add_bullet_p(doc, "**High-Margin International Engine & PBNA Energy Pivot:** International divisions (~41% of FY25 rev, rising to 45% by FY30E) delivered +4.5% to +9.0% organic growth in 9M FY26, led by asset-light IB Franchise (40.6% GAAP EBIT margin). Swapping Rockstar US/Canada into a $1.48B Celsius preferred stake plus exclusive Alani Nu distribution and poppi ($1.9B) unlocks gradual PBNA margin expansion.", bullet_char="■ ", size=8.1)
    add_bullet_p(doc, "**CapEx Normalization (<5% Rev) Restores $10.7B–$13.6B FCF & >1.35x Dividend Coverage:** Under new CFO Steve Schmitt (ex-Walmart U.S. CFO), CapEx falls from its 6.0% FY23 peak to 4.6% in FY26E and 4.5% steady-state, lifting Levered FCF from $7.67B (FY25A) to $10.70B (FY26E) and $13.55B (FY30E) to fund $8.9B+ annual shareholder returns organically.", bullet_char="■ ", size=8.1)

    # Page 1 Figure 1 (Compact width so full Financial Summary Table stays cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", "Figure 1 — 24-Month Indexed Price Performance: PEP vs. KO, XLP & S&P 500", "Yahoo Finance (yfinance) daily closes through 2026-11-27.", width_in=4.05)

    # Page 1 Financial Summary Table (FY2023A–FY2028E)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Financial Summary ($M, ex EPS)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Net Revenue ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["YoY Revenue Growth %"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Operating Profit (EBIT, $M)"] + [fmt_m(ws_is.cell(14, c).value) for c in p1_cols],
        ["GAAP Operating Margin %"] + [fmt_pct(ws_is.cell(15, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(34, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in p1_cols],
        ["Non-GAAP Core EPS (Memo, $)"] + [fmt_eps(ws_is.cell(37, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(36, c).value) for c in p1_cols],
        ["Dividends / Share ($)"] + [fmt_eps(ws_is.cell(30, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 2, 5, 7}, highlight_rows={5}, font_size=7.2)

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_p(doc, "Note: Table of Contents page numbers populate automatically upon rendering in LibreOffice / Microsoft Word. All forward estimates are tagged [ASSUMPTION]; GAAP and Non-GAAP metrics are explicitly separated throughout.", size=8.3, italic=True)
    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCORECARD & CATALYSTS (From thesis.md)
    # =========================================================================
    add_heading_styled(doc, "1. INVESTMENT THESIS, PILLARS & CATALYST ROADMAP", level=1)
    th_secs = parse_md_sections(THESIS_MD.read_text(encoding="utf-8"))
    for k in ["1. CORE INVESTMENT THESIS", "2. KEY THESIS PILLARS (FALSIFIABLE)", "3. KEY THESIS RISKS & DISCONFIRMING EVIDENCE (STOP-LOSS TRIGGERS)", "4. THESIS SCORECARD", "5. UPCOMING CATALYST CALENDAR"]:
        if k in th_secs:
            add_heading_styled(doc, k.split(". ", 1)[-1].title(), level=2)
            render_md_block(doc, th_secs[k])

    # =========================================================================
    # SECTION 2: COMPANY 101 — BUSINESS, MANAGEMENT, INDUSTRY & RISKS (Task 1 Verbatim + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. COMPANY 101: BUSINESS OVERVIEW, STRATEGY & COMPETITIVE LANDSCAPE", level=1)
    t1_secs = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    t1_chart_inject = {
        "1. COMPANY OVERVIEW": [
            ("chart_07_beverages_vs_convenient_foods_mix.png", "Figure 7 — Dual-Engine Portfolio Mix: Convenient Foods (58%) vs. Beverages (42%)", "FY2025 Form 10-K Note 1 (Table 42)."),
            ("chart_05_segment_margin_comparison.png", "Figure 5 — Segment Profitability: Asset-Light IB Franchise (40.6%) vs. PBNA", "FY2025 Form 10-K Note 1 & Q3 FY2026 Form 10-Q Note 1."),
        ],
        "4. PRODUCTS & PORTFOLIO ARCHITECTURE": [
            ("chart_06_q3_2026_organic_volume_vs_price.png", "Figure 6 — 9M FY2026 Organic Growth Bridge: PFNA Volume Inflection via PPA Reset", "Q3 FY2026 Form 10-Q (Item 2, Table 64)."),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_16_competitive_margin_vs_growth.png", "Figure 16 — Competitive Margin Benchmark: PEP vs. 9 Global Peers", "Comparable Companies tab (yfinance LTM data as of 2026-11-30)."),
        ],
    }

    t1_order = [
        "1. COMPANY OVERVIEW",
        "2. COMPANY HISTORY & STRATEGIC EVOLUTION",
        "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE",
        "4. PRODUCTS & PORTFOLIO ARCHITECTURE",
        "5. CUSTOMERS, DISTRIBUTION & GO-TO-MARKET MODEL",
        "6. INDUSTRY OVERVIEW",
        "7. COMPETITIVE LANDSCAPE",
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)",
        "9. RISK ASSESSMENT",
    ]
    for sec_k in t1_order:
        if sec_k in t1_secs:
            add_heading_styled(doc, sec_k, level=2)
            render_md_block(doc, t1_secs[sec_k])
            for fn, cap, src in t1_chart_inject.get(sec_k, []):
                add_chart(doc, fn, cap, src, width_in=5.8)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, 3-STATEMENT PROJECTIONS & SCENARIOS (Task 2 Excel + Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1)

    add_heading_styled(doc, "3.1 Consolidated Revenue Trajectory & Six-Segment GAAP Model", level=2)
    add_body_p(doc, "PepsiCo's consolidated net revenue grew from $86,392M in FY2022A to $93,925M in FY2025A and accelerated to $98,241M in LTM Q3 FY2026 (+6.7% reported / +2.7% organic in 9M FY2026; Q3 FY2026 Form 10-Q). Following management's Q3 FY2026 guidance raise to approximately +6% full-year net revenue growth, our Base Case models FY2026E net revenue of $99,752M (+6.2% YoY), compounding at a 4.0% annual pace from FY2026E to FY2030E ($116,555M; 4.4% 5-year CAGR from FY2025A) [ASSUMPTION]. Key segment drivers include PFNA inflecting from +0.2% in FY2026E (PPA affordability reset) to +2.2%–3.0% annual growth in FY2027E–FY2030E, PBNA growing +6.5% in FY2026E (full-year poppi and Alani Nu distribution lift) before normalizing to +2.6%–2.8%, and the four International segments (IB Franchise, EMEA, LatAm Foods, Asia Pacific Foods) compounding at +5.0%–7.5% annually to lift International revenue share from 40.7% (FY2025A) to 45.3% (FY2030E) [ASSUMPTION].")

    # Segment Revenue Table (FY23A–FY30E)
    rm_cols = [2, 3, 4, 7, 8, 9, 10, 11, 12]
    rm_hdrs = ["GAAP Segment ($M)"] + [ws_rev.cell(5, c).value for c in rm_cols]
    rm_rows = []
    for r in range(6, 12):
        rm_rows.append([ws_rev.cell(r, 1).value] + [fmt_m(ws_rev.cell(r, c).value) for c in rm_cols])
    rm_rows.append(["Total Net Revenue"] + [fmt_m(ws_rev.cell(12, c).value) for c in rm_cols])
    rm_rows.append(["YoY Growth %"] + ["—" if c == 2 else fmt_pct(ws_rev.cell(13, c).value) for c in rm_cols])
    rm_rows.append(["International % of Total"] + [fmt_pct(ws_rev.cell(27, c).value) for c in rm_cols])
    add_styled_table(doc, rm_hdrs, rm_rows, bold_rows={7, 8}, highlight_rows={6}, font_size=7.2)

    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Net Revenue ($B) & YoY Growth Trajectory (FY2022A–FY2030E)", "FY2024/FY2025 Form 10-K, Q3 FY2026 Form 10-Q, & Base Case Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Net Revenue by Reportable GAAP Segment (FY2023A–FY2030E)", "FY2025 Form 10-K Note 1 (6 GAAP Segments) & Base Case Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography & International Growth Engine Shift", "FY2025 Form 10-K Note 1 (Table 45) & Base Case Model [ASSUMPTION].", width_in=5.9)

    add_heading_styled(doc, "3.2 Profitability, Margin Bridge & Full Income Statement (US GAAP)", level=2)
    add_body_p(doc, "GAAP profitability in FY2025A ($11,498M EBIT, 12.2% margin; $6.00 GAAP Diluted EPS) was temporarily depressed by $1,993M of pre-tax intangible impairment charges (-212 bps, principally $1,863M on Rockstar Energy and $80M on Be & Cheery; FY2025 Form 10-K Note 4). With those non-cash impairments behind the Company—and LTM Q3 FY2026 GAAP EBIT already rebounding to $15,053M (15.3% margin)—we forecast consolidated Gross Margin expanding +80 bps from 54.3% (FY2026E) to 55.1% (FY2030E) via productivity savings and higher-margin international mix, while SG&A leverages modestly from 39.1% to 38.9% (SBC strictly expensed inside SG&A at ~0.33% of revenue) [ASSUMPTION]. Consequently, GAAP EBIT margin expands +100 bps from 15.2% ($15,162M) in FY2026E to 16.2% ($18,882M) by FY2030E, driving GAAP Diluted EPS from $7.80 (FY2026E) to $10.08 (FY2030E; +6.6% 4Y CAGR) and Non-GAAP Core Diluted EPS (Memo) from $8.25 to $10.53 [ASSUMPTION].")

    # Full Income Statement Table (FY22A–FY30E, 9 annual cols + LTM -> show FY23A–FY30E for crisp fit!)
    is_t_cols = [3, 4, 5, 6, 7, 8, 9, 10, 11]
    is_hdrs = ["Income Statement ($M)"] + [ws_is.cell(4, c).value for c in is_t_cols]
    is_rows = [
        ["Net Revenue"] + [fmt_m(ws_is.cell(5, c).value) for c in is_t_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in is_t_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(8, c).value) for c in is_t_cols],
        ["Gross Margin %"] + [fmt_pct(ws_is.cell(9, c).value) for c in is_t_cols],
        ["SG&A (incl. D&A & SBC)"] + [fmt_m(ws_is.cell(10, c).value) for c in is_t_cols],
        ["Impairment of Intangibles"] + [fmt_m(ws_is.cell(13, c).value) for c in is_t_cols],
        ["Operating Profit (GAAP EBIT)"] + [fmt_m(ws_is.cell(14, c).value) for c in is_t_cols],
        ["GAAP EBIT Margin %"] + [fmt_pct(ws_is.cell(15, c).value) for c in is_t_cols],
        ["Net Interest & Pension"] + [fmt_m((ws_is.cell(16, c).value or 0) + (ws_is.cell(17, c).value or 0)) for c in is_t_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_m(ws_is.cell(18, c).value) for c in is_t_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(19, c).value) for c in is_t_cols],
        ["Net Income Attr. to PEP"] + [fmt_m(ws_is.cell(23, c).value) for c in is_t_cols],
        ["Diluted Shares (M)"] + [f"{ws_is.cell(27, c).value:,.0f}" for c in is_t_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in is_t_cols],
        ["Memo: GAAP EBITDA ($M)"] + [fmt_m(ws_is.cell(34, c).value) for c in is_t_cols],
        ["Memo: Non-GAAP Core EPS ($)"] + [fmt_eps(ws_is.cell(37, c).value) for c in is_t_cols],
    ]
    add_styled_table(doc, is_hdrs, is_rows, bold_rows={0, 2, 6, 11, 14}, highlight_rows={6, 13}, font_size=7.0)

    add_chart(doc, "chart_08_gross_margin_trajectory.png", "Figure 8 — Consolidated Gross Profit ($B) & Gross Margin Trajectory (FY2022A–FY2030E)", "FY2024/FY2025 Form 10-K & Base Case Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_09_ebit_ebitda_margins.png", "Figure 9 — GAAP EBIT & EBITDA Margin Recovery Post-Impairment Trough", "FY2024/FY2025 Form 10-K & Base Case Model [ASSUMPTION]; SBC strictly expensed.", width_in=5.8)
    add_chart(doc, "chart_10_eps_and_dividend_king.png", "Figure 10 — GAAP Diluted EPS, Non-GAAP Core EPS (Memo) & Dividend King DPS", "FY2024/FY2025 Form 10-K, Q3 FY2026 8-K, & Base Case Model [ASSUMPTION].", width_in=5.8)

    add_heading_styled(doc, "3.3 Cash Flow Generation, CapEx Normalization & Balance Sheet Strength", level=2)
    add_body_p(doc, "Capital discipline is the central financial inflection of our Buy thesis. During FY2022–FY2024, PepsiCo executed a heavy supply-chain and digital modernization cycle ($5.2B–$5.5B annual CapEx, peaking at 6.0% of revenue in FY2023), temporarily constraining Levered Free Cash Flow ($7.67B in FY2025A, barely covering $7.64B of dividends). Under CFO Steve Schmitt (appointed November 2025), FY2026 CapEx is explicitly guided below 5% of net revenue (4.2% LTM Q3 FY2026; modeled at 4.6% in FY2026E and 4.5% in FY2027E–FY2030E [ASSUMPTION]). Combined with PepsiCo's structurally negative working capital cycle (DSO ~44 days + DIO ~49 days vs. DPO incl. accrued trade liabilities ~220 days), Levered FCF expands from $7,672M (FY2025A) to $10,698M (FY2026E) and $13,553M (FY2030E)—lifting dividend FCF coverage to 1.34x–1.43x while organically deleveraging Net Debt/EBITDA from 2.66x (FY2025A) and 2.18x (Q3 FY2026A) toward 1.49x by FY2030E [ASSUMPTION].")

    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [ws_is.cell(4, c).value for c in [3, 4, 5, 7, 8, 9, 10, 11]]
    cf_is_cols = [3, 4, 5, 7, 8, 9, 10, 11]
    bs_match_cols = [2, 3, 4, 6, 7, 8, 9, 10]
    cf_rows = [
        ["Cash Flow from Operations (CFO)"] + [fmt_m(ws_cf.cell(15, c).value) for c in cf_is_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in cf_is_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_m(ws_cf.cell(36, c).value) for c in cf_is_cols],
        ["FCF Margin (% of Revenue)"] + [fmt_pct(ws_cf.cell(37, c).value) for c in cf_is_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(25, c).value) for c in cf_is_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(26, c).value) for c in cf_is_cols],
        ["Ending Unrestricted Cash (BS Tie)"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_match_cols],
        ["Total Gross Debt (ST + LT)"] + [fmt_m(ws_bs.cell(46, c).value) for c in bs_match_cols],
        ["Net Debt (Gross Debt - Cash & ST Inv)"] + [fmt_m(ws_bs.cell(47, c).value) for c in bs_match_cols],
        ["Net Debt / GAAP EBITDA (x)"] + [f"{ws_bs.cell(48, c).value:.2f}x" for c in bs_match_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(20, c).value) for c in bs_match_cols],
        ["Total Equity (incl. NCI)"] + [fmt_m(ws_bs.cell(37, c).value) for c in bs_match_cols],
        ["Balance Sheet Check (A - L - E)"] + [f"{ws_bs.cell(39, c).value:.2f}" for c in bs_match_cols],
    ]
    add_styled_table(doc, cf_hdrs, cf_rows, bold_rows={0, 2, 6, 8, 10, 11}, highlight_rows={2, 12}, font_size=7.1)

    add_chart(doc, "chart_11_fcf_and_capex_normalization.png", "Figure 11 — CapEx Normalization (<5% Rev) Driving FCF Inflection & Dividend Coverage", "FY2024/FY2025 Form 10-K, Q3 FY2026 Guidance, & Cash Flow Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_12_cash_returns_allocation.png", "Figure 12 — Capital Allocation: Dividends, Share Repurchases & CapEx ($B)", "FY2024/FY2025 Form 10-K & Cash Flow Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_13_working_capital_cycle.png", "Figure 13 — Working Capital Efficiency & Structurally Negative Cash Conversion Cycle", "FY2024/FY2025 Form 10-K & Balance Sheet Model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_14_debt_maturity_schedule.png", "Figure 14 — Senior Notes Maturity Ladder (FY25 10-K) & Deleveraging Trajectory", "FY2025 Form 10-K Note 8 (Table 81) & Balance Sheet Model [ASSUMPTION].", width_in=5.9)

    add_heading_styled(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(doc, "All three scenarios are wired via a single workbook-wide Case selector (Scenarios!B4, CHOOSE 1/2/3) with verified 0.00 Balance Sheet checks across every period and case. In our Bear Case (25% weight, $122.39 blended value), GLP-1 snacking attrition and prolonged North America promotional subsidies cap FY2030E revenue at $105.2B and compress GAAP EBIT margins to 13.7% (2.0% terminal g, 11.5x exit). In our Bull Case (20% weight, $227.26 blended value), full PFNA volume recovery, PBNA expansion toward mid-teens operating margins, and sustained high-single-digit international growth lift FY2030E revenue to $124.1B and GAAP EBIT margin to 18.0% (3.0% g, 15.0x exit). The Probability-Weighted Expected Value of $172.94 closely corroborates our $176.00 Base Target with an attractive ~3.7:1 upside/downside skew from $144.60.")
    add_chart(doc, "chart_15_scenario_revenue_ebit.png", "Figure 15 — Bear / Base / Bull Scenario Valuation & FY2030E Operating Divergence", "PEP_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs [ASSUMPTION]).", width_in=5.9)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Task 3 Prose + Inline Valuation Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET ($176.00)", level=1)
    v_secs = parse_md_sections(VALUATION_MD.read_text(encoding="utf-8"))

    v_chart_inject = {
        "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC)": [
            ("chart_17_wacc_and_capital_structure.png", "Figure 17 — Gross-Capitalization WACC Build (6.99% Discount Rate)", "PEP_Financial_Model_2026-11-30.xlsx (WACC tab; ^TNX 4.936% as of 2026-11-27)."),
        ],
        "4. DISCOUNTED CASH FLOW (DCF) VALUATION (EOY DISCOUNTING)": [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — DCF Perpetuity Enterprise-to-Equity Value Waterfall Bridge ($B)", "PEP_Financial_Model_2026-11-30.xlsx (DCF tab; incl. $1.48B Celsius Preferred)."),
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF Perpetuity 5×5 Sensitivity Heatmap (WACC × Terminal Growth g)", "PEP_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT matrix)."),
        ],
        "5. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)": [
            ("chart_30_comps_growth_vs_multiple.png", "Figure 30 — Peer Regression: LTM EBITDA Margin vs. LTM EV/EBITDA Multiple", "Comparable Companies tab (yfinance LTM data 2026-11-30)."),
            ("chart_31_peer_multiples_comparison.png", "Figure 31 — Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E)", "Comparable Companies tab (yfinance 2026-11-30)."),
        ],
        "6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK": [
            ("chart_32_valuation_football_field.png", "Figure 32 — PepsiCo (NASDAQ: PEP) Valuation Football Field Summary", "PEP_Financial_Model_2026-11-30.xlsx (Valuation Summary tab)."),
        ],
    }

    for k in [
        "1. EXECUTIVE VALUATION SUMMARY",
        "2. ENTERPRISE VALUE BRIDGE & DILUTED SHARE COUNT",
        "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "4. DISCOUNTED CASH FLOW (DCF) VALUATION (EOY DISCOUNTING)",
        "5. COMPARABLE COMPANY ANALYSIS (9 GLOBAL PEERS)",
        "6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK",
        "7. KEY CATALYSTS & RISKS TO PRICE TARGET",
    ]:
        if k in v_secs:
            add_heading_styled(doc, f"4.{k}", level=2)
            render_md_block(doc, v_secs[k])
            for fn, cap, src in v_chart_inject.get(k, []):
                add_chart(doc, fn, cap, src, width_in=5.8)

    # =========================================================================
    # APPENDICES (A: Extended Tables, B: Hyperlinked Sources, C: Mandatory Disclosures)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "APPENDIX A: EXTENDED HISTORICAL SEGMENT & GEOGRAPHIC REFERENCE TABLES", level=1)

    # Historical Segment Operating Profit Table
    seg_op_hdrs = ["Segment GAAP Operating Profit ($M)", "FY2023A", "FY2024A", "FY2025A", "9M FY25A", "9M FY26A", "LTM Q3 26A", "FY25 Mgn", "LTM Mgn"]
    seg_op_rows = []
    for r in range(31, 37):
        seg_op_rows.append(
            [ws_rev.cell(r, 1).value]
            + [fmt_m(ws_rev.cell(r, c).value) for c in range(2, 8)]
            + [fmt_pct(ws_rev.cell(r, 8).value), fmt_pct(ws_rev.cell(r, 9).value)]
        )
    seg_op_rows.append(["Total Segment Operating Profit"] + [fmt_m(ws_rev.cell(37, c).value) for c in range(2, 8)] + ["—", "—"])
    seg_op_rows.append(["Corporate Unallocated Expenses"] + [fmt_m(ws_rev.cell(38, c).value) for c in range(2, 8)] + ["—", "—"])
    seg_op_rows.append(["Consolidated GAAP Operating Profit"] + [fmt_m(ws_rev.cell(39, c).value) for c in range(2, 8)] + [fmt_pct(ws_rev.cell(39, 8).value), fmt_pct(ws_rev.cell(39, 9).value)])
    add_styled_table(doc, seg_op_hdrs, seg_op_rows, bold_rows={6}, highlight_rows={8}, font_size=7.4)

    # Geographic Breakdown Table (FY23A–FY25A)
    geo_hdrs = ["Disclosed Country ($M, 10-K Note 1)", "FY2023A", "FY2024A", "FY2025A", "FY25 Mix %", "FY23–25 CAGR"]
    geo_rows = []
    for r in range(43, 52):
        geo_rows.append([
            ws_rev.cell(r, 1).value,
            fmt_m(ws_rev.cell(r, 2).value),
            fmt_m(ws_rev.cell(r, 3).value),
            fmt_m(ws_rev.cell(r, 4).value),
            fmt_pct(ws_rev.cell(r, 5).value),
            fmt_pct(ws_rev.cell(r, 6).value),
        ])
    geo_rows.append(["Total Geographic Net Revenue", fmt_m(ws_rev.cell(52, 2).value), fmt_m(ws_rev.cell(52, 3).value), fmt_m(ws_rev.cell(52, 4).value), "100.0%", fmt_pct((ws_rev.cell(52, 4).value/ws_rev.cell(52, 2).value)**0.5 - 1)])
    add_styled_table(doc, geo_hdrs, geo_rows, highlight_rows={9}, font_size=7.8)

    # APPENDIX B: Data Sources & References (Clickable Hyperlinks)
    add_heading_styled(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources_list = [
        ("PepsiCo, Inc. FY2025 Form 10-K (FY ended Dec 27, 2025; filed 2026-02-03)", "https://www.sec.gov/Archives/edgar/data/77476/000007747626000007/pep-20251227.htm"),
        ("PepsiCo, Inc. FY2024 Form 10-K (FY ended Dec 28, 2024; filed 2025-02-04)", "https://www.sec.gov/Archives/edgar/data/77476/000007747625000007/pep-20241228.htm"),
        ("PepsiCo, Inc. Q3 FY2026 Form 10-Q (36 weeks ended Sep 5, 2026; filed 2026-10-08)", "https://www.sec.gov/Archives/edgar/data/77476/000007747626000048/pep-20260905.htm"),
        ("PepsiCo, Inc. Q3 FY2026 Earnings Release (Form 8-K, Exhibit 99.1; filed 2026-10-08)", "https://www.sec.gov/Archives/edgar/data/77476/000007747626000050/pep-20261008.htm"),
        ("PepsiCo, Inc. 2026 Definitive Proxy Statement (Form DEF 14A; filed 2026-03-27)", "https://www.sec.gov/Archives/edgar/data/77476/000130817926000169/pep015012_def14a.htm"),
        ("PepsiCo, Inc. Form 8-K — CFO Appointment: Stephen Schmitt (filed 2025-10-09)", "https://www.sec.gov/Archives/edgar/data/77476/000007747625000055/pep-20251003.htm"),
        ("PepsiCo, Inc. Form 8-K — North America Executive Transition (filed 2025-12-15)", "https://www.sec.gov/Archives/edgar/data/77476/000007747625000062/pep-20251215.htm"),
        ("PepsiCo, Inc. Form 8-K — Independent Director Election: Joaquin Duato (filed 2026-09-17)", "https://www.sec.gov/Archives/edgar/data/77476/000007747626000042/pep-20260917.htm"),
        ("PepsiCo, Inc. Form 8-K — EUR 1.0B Senior Notes Offering (filed 2026-10-16)", "https://www.sec.gov/Archives/edgar/data/77476/000110465926116626/tm2627433d2_8k.htm"),
        ("SEC EDGAR Company Filings & XBRL CompanyFacts — PepsiCo, Inc. (CIK 0000077476)", "https://www.sec.gov/edgar/browse/?CIK=0000077476"),
        ("Yahoo Finance Market Data (PEP Close $144.60, ^TNX 4.936% as of 2026-11-27; Global Peer Comps)", "https://finance.yahoo.com/quote/PEP/"),
    ]
    for idx, (label, url) in enumerate(sources_list, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(2.5)
        r_n = p.add_run(f"{idx}. {label} — ")
        r_n.font.name = "Calibri"
        r_n.font.size = Pt(8.8)
        add_hyperlink(p, url, url)

    # APPENDIX C: Mandatory Disclosures & Important Disclaimers
    add_heading_styled(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    add_body_p(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This document is an internal research draft prepared strictly for review, verification, and supervisory sign-off by qualified equity research personnel. It has NOT been approved for external publication, client distribution, or public release.", size=8.8)
    add_body_p(doc, "NOT INVESTMENT ADVICE OR SOLICITATION: Nothing contained in this report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to engage in any securities transaction. Investors should conduct independent due diligence and consult registered financial and tax advisors before making any investment decision.", size=8.8)
    add_body_p(doc, "METHODOLOGY, GAAP/NON-GAAP SEPARATION & ASSUMPTIONS: Historical financial data are sourced from PepsiCo, Inc.'s primary SEC EDGAR filings (FY2024 Form 10-K, FY2025 Form 10-K, Q3 FY2026 Form 10-Q, Form 8-K, and Form DEF 14A) and verified programmatically against SEC XBRL CompanyFacts. All forward-looking projections, scenario probabilities, WACC parameters, and valuation methodology weights are explicit analyst estimates marked [ASSUMPTION] and are subject to substantial forecasting risk. US GAAP metrics (including Stock-Based Compensation expensed inside SG&A, EBIT, EBITDA, and DCF UFCF) are explicitly separated from Non-GAAP Core EPS memo disclosures throughout this report.", size=8.8)
    add_body_p(doc, "RATING SYSTEM DEFINITION: Buy = 12-Month Expected Price Return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings are mechanically linked to the blended valuation model output (PEP_Financial_Model_2026-11-30.xlsx) prior to supervisory committee review.", size=8.8)

    sign_hdrs = ["Review Stage", "Assigned Reviewer / Status", "Date"]
    sign_rows = [
        ["Primary Coverage Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "2026-11-30"],
        ["Supervisory Analyst / Research Director", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"],
        ["Compliance & Disclosures Sign-Off", "[COMPLIANCE REVIEW — PENDING]", "2026-11-30"],
    ]
    add_styled_table(doc, sign_hdrs, sign_rows, col_aligns=["left", "left", "center"], font_size=8.2)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    main()
