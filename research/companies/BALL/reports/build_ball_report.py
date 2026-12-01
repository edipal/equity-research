#!/usr/bin/env python3
"""Programmatically assemble the institutional Initiating Coverage DOCX report for Ball Corporation (NYSE: BALL).

Reads reconciled cached values directly from BALL_Financial_Model_2026-11-30.xlsx (data_only=True),
integrates Task 1 prose verbatim (converted cleanly to native Word styles with zero raw markdown tokens),
embeds all 22 300-DPI PNG charts (<= 6.0" width), adds clickable SEC EDGAR hyperlinks, Word TOC & PAGE fields,
and includes mandatory Appendix C: Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import json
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
BALL_DIR = REPO_ROOT / "research" / "companies" / "BALL"
DATA_DIR = BALL_DIR / "data"
MODEL_PATH = BALL_DIR / "models" / "BALL_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = BALL_DIR / "reports" / "BALL_Research_Document_2026-11-30.md"
VALUATION_MD = BALL_DIR / "reports" / "BALL_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = BALL_DIR / "reports" / "charts"
OUT_DOCX = BALL_DIR / "reports" / "BALL_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
DRAFT_HEX = "FFF2CC"

C_NAVY = RGBColor(0x1F, 0x4E, 0x79)
C_DARK = RGBColor(0x26, 0x26, 0x26)
C_GREY = RGBColor(0x59, 0x59, 0x59)
C_RED = RGBColor(0x9C, 0x00, 0x06)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_table_borders(table, color: str = "BFBFBF") -> None:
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


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def add_hyperlink(paragraph, text: str, url: str) -> None:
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
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(color)
    rPr.append(u)
    new_run.append(rPr)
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


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color=C_DARK) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, \\$) cleanly into native Word runs with zero raw tokens."""
    # Unescape escaped dollars from markdown
    text = text.replace("\\$", "$")
    # Convert markdown links [label](url) to clickable hyperlinks cleanly
    link_pattern = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)")
    pos = 0
    for m in link_pattern.finditer(text):
        if m.start() > pos:
            _append_styled_segment(paragraph, text[pos:m.start()], base_size, base_color)
        add_hyperlink(paragraph, m.group(1), m.group(2))
        pos = m.end()
    if pos < len(text):
        _append_styled_segment(paragraph, text[pos:], base_size, base_color)


def _append_styled_segment(paragraph, seg: str, base_size: float, base_color) -> None:
    # Remove backticks cleanly (keep text inside)
    seg = seg.replace("`", "")
    # Parse **bold** and *italic*
    token_re = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    for part in token_re.split(seg):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*"):
            r = paragraph.add_run(part[1:-1])
            r.italic = True
        else:
            r = paragraph.add_run(part)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_heading_styled(doc, text: str, level: int = 1) -> None:
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else (8 if level == 2 else 6))
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("**", "").replace("`", "").replace("\\$", "$"))
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = C_NAVY
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = C_NAVY
    else:
        r.font.size = Pt(10.2)
        r.font.color.rgb = C_DARK


def add_body(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet(doc, text: str, bullet_char: str = "•", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(f"{bullet_char} ")
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = C_NAVY
    add_rich_runs(p, text, base_size=size)


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        cp.paragraph_format.keep_with_next = True
        cr = cp.add_run(caption)
        cr.font.name = "Calibri"
        cr.font.size = Pt(9.5)
        cr.font.bold = True
        cr.font.color.rgb = C_NAVY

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
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h).replace("**", "").replace("`", "").replace("\\$", "$"))
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = C_WHITE
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = TOTAL_HEX if i in highlight_rows else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        is_b = (i in bold_rows) or (i in highlight_rows)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "").replace("\\$", "$")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_b; r.font.color.rgb = C_DARK
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source}")
        sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.italic = True; sr.font.color.rgb = C_GREY


def add_chart(doc, fname: str, caption: str, source: str, width_in: float = 5.95) -> None:
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cp = doc.add_paragraph()
    cp.paragraph_format.space_before = Pt(6)
    cp.paragraph_format.space_after = Pt(2)
    cp.paragraph_format.keep_with_next = True
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"; cr.font.size = Pt(9.3); cr.font.bold = True; cr.font.color.rgb = C_NAVY

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0); pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(5)
    sr = sp.add_run(f"Source: {source}")
    sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.italic = True; sr.font.color.rgb = C_GREY


def render_markdown_section(doc, md_lines: list[str], inline_charts: dict[str, tuple[str, str, str]] | None = None) -> None:
    """Convert clean markdown prose, subheadings, bullets, and tables into native Word paragraphs/tables."""
    inline_charts = inline_charts or {}
    i = 0
    n = len(md_lines)
    while i < n:
        ln = md_lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            title = ln[4:].strip()
            add_heading_styled(doc, title, level=3)
            i += 1
            continue
        if ln.startswith("## "):
            title = ln[3:].strip()
            add_heading_styled(doc, title, level=2)
            # Check if an inline chart is keyed to this heading prefix
            for key, (cfn, ccap, csrc) in list(inline_charts.items()):
                if key.lower() in title.lower():
                    # Will insert after the section's first paragraph or at end — let's track below!
                    pass
            i += 1
            continue
        # Markdown table block
        if ln.startswith("|") and i + 1 < n and md_lines[i + 1].strip().startswith("|---"):
            tbl_lines = []
            while i < n and md_lines[i].strip().startswith("|"):
                tbl_lines.append(md_lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            data_rows = []
            b_rows = set()
            for r_idx, tln in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in tln.strip("|").split("|")]
                if len(cells) < len(headers):
                    cells += [""] * (len(headers) - len(cells))
                if any("**" in c for c in cells[:2]) and ("Total" in cells[0] or "Consolidated" in cells[0] or "Ball Corporation" in cells[0] or "Top 3" in cells[0]):
                    b_rows.add(r_idx)
                data_rows.append(cells[:len(headers)])
            add_styled_table(doc, headers, data_rows, right_align_from=2 if len(headers) >= 5 else 1, bold_rows=b_rows, font_size=7.9)
            continue
        # Bullet or numbered list
        if re.match(r"^[-*•]\s+", ln):
            add_bullet(doc, re.sub(r"^[-*•]\s+", "", ln), bullet_char="•")
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, re.sub(r"^\d+\.\s+", "", ln), bullet_char="▪")
            i += 1
            continue
        # Italicized source note line
        if ln.startswith("*Source:") and ln.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("\\$", "$").replace("`", ""))
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.italic = True; r.font.color.rgb = C_GREY
            i += 1
            continue
        # Standard paragraph
        add_body(doc, ln)
        i += 1


def fmt_c(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_p(v, dec=1) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_d2(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_m(v, dec=2) -> str:
    if v is None:
        return "—"
    return f"{float(v):.{dec}f}x"


def build_docx() -> None:
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_comp = wb["Comparable Companies"]

    doc = Document()

    # Page setup: Letter, 0.7" margins (usable width = 7.1" -> 6.0" charts fit with ample breathing room!)
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.68)
        section.bottom_margin = Inches(0.68)
        section.left_margin = Inches(0.70)
        section.right_margin = Inches(0.70)
        section.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("BALL CORPORATION (NYSE: BALL)  |  INITIATING COVERAGE — DRAFT FOR ANALYST REVIEW")
        hr.font.name = "Calibri"; hr.font.size = Pt(8); hr.font.color.rgb = C_GREY

        # Running Footer (Pages 2+)
        fp = section.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8); fr1.font.color.rgb = C_GREY
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8); r_pg.font.color.rgb = C_GREY
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(8); fr2.font.color.rgb = C_GREY
        r_num = fp.add_run(); r_num.font.name = "Calibri"; r_num.font.size = Pt(8); r_num.font.color.rgb = C_GREY
        add_field(r_num, "NUMPAGES")

        # First-page footer
        f1 = section.first_page_footer.paragraphs[0]
        f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_first = f1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Page 1")
        fr_first.font.name = "Calibri"; fr_first.font.size = Pt(7.8); fr_first.font.bold = True; fr_first.font.color.rgb = C_RED

    # Base Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = C_DARK

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT SHEET (Institutional Dense Layout)
    # =========================================================================
    # Draft Banner Box
    draft_tbl = doc.add_table(rows=1, cols=1)
    draft_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    dc = draft_tbl.rows[0].cells[0]
    shade_cell(dc, DRAFT_HEX)
    set_cell_margins(dc, top=35, bottom=35, left=80, right=80)
    dp = dc.paragraphs[0]
    dp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    dp.paragraph_format.space_before = Pt(0); dp.paragraph_format.space_after = Pt(0)
    dr = dp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    dr.font.name = "Calibri"; dr.font.size = Pt(8.5); dr.font.bold = True; dr.font.color.rgb = C_RED

    # Navy Masthead Banner: INITIATING COVERAGE
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = hdr_tbl.rows[0].cells[0], hdr_tbl.rows[0].cells[1]
    c0.width = Inches(4.7); c1.width = Inches(2.4)
    shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
    set_cell_margins(c0, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c1, top=80, bottom=80, left=60, right=100)

    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(2)
    r0a = p0.add_run("INITIATING COVERAGE\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(10); r0a.font.bold = True; r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r0b = p0.add_run("Ball Corporation (NYSE: BALL)")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(17); r0b.font.bold = True; r0b.font.color.rgb = C_WHITE
    r0c = p0.add_run("\nPure-Play Aluminum Packaging Compounder; Strong Execution Priced In at 11.6x EBITDA")
    r0c.font.name = "Calibri"; r0c.font.size = Pt(9.2); r0c.font.italic = True; r0c.font.color.rgb = C_WHITE

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: HOLD\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(14); r1a.font.bold = True; r1a.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66)
    r1b = p1.add_run("12M Target: $73.50 (+9.6%)\nPrice (Nov 27): $67.05\nTotal Return: +10.8% (1.2% Div.)")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(9.0); r1b.font.bold = True; r1b.font.color.rgb = C_WHITE

    # Analyst & Market Snapshot Ribbon
    snap_tbl = doc.add_table(rows=2, cols=4)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    meta_grid = [
        ["Analyst: [ANALYST NAME — REVIEW REQUIRED]", "Report Date: 2026-11-30", "Market Close: 2026-11-27", "Sector: Rigid Packaging / Materials"],
        ["52W Range: $46.65 – $69.58", "Diluted Mkt Cap: $17,589M (262.3M sh)", "Enterprise Value: $24,221M", "WACC: 8.24% | Base g: 2.50% | Exit: 10.0x"],
    ]
    for ri, mrow in enumerate(meta_grid):
        for ci, val in enumerate(mrow):
            cell = snap_tbl.rows[ri].cells[ci]
            shade_cell(cell, SUBHDR_HEX if ri == 0 else "FFFFFF")
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"; r.font.size = Pt(7.8); r.font.bold = (ri == 0); r.font.color.rgb = C_DARK

    # Page 1: 4 Quantified Investment Thesis Bullets
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(5); p_th.paragraph_format.space_after = Pt(2)
    r_th = p_th.add_run("KEY INVESTMENT HIGHLIGHTS")
    r_th.font.name = "Calibri"; r_th.font.size = Pt(10); r_th.font.bold = True; r_th.font.color.rgb = C_NAVY

    p1_bullets = [
        "**Initiate at Hold with $73.50 12-Month Target (+9.6% Price Return; +10.8% Total Return):** Our 50/25/25 blend of Perpetuity DCF ($80.21; 8.24% WACC, 2.50% g, EOY), Exit Multiple DCF ($71.13; 10.0x FY30E EBITDA), and Global Rigid Packaging Comps ($62.54; 9.75x FY27E EBITDA) yields $73.52 raw ($73.50 rounded). After rallying +43.7% off its 52-week low to 11.56x LTM Adjusted EBITDA (vs. 8.57x 10-peer median and Crown Holdings CCK at 8.93x–9.16x), BALL's operational quality is largely priced in.",
        "**Pure-Play Aluminum Packaging Compounder Post-$5.6B Aerospace Exit:** Divesting Ball Aerospace in Feb 2024 reset Net Debt/EBITDA from 4.4x to ~2.6x–2.9x, funded $3.50B of FY24–FY25 shareholder returns (cutting diluted shares -15.9%), and sharpened capital allocation toward high-ROIC packaging additions (Florida Can, Benepack Europe 80%, Millersburg OR, plus announced Baruth, Germany and Uttar Pradesh, India greenfields).",
        "**Looking Through 2026 Aluminum Pass-Through & Non-Cash UK Pension Noise:** 9M 2026 net sales surged +20.1% YoY to $11,788M primarily on contractual LME + Midwest Premium pass-through (+$1.55B raw materials), creating optical margin dilution even as global shipments rose +4.7% in Q3 2026 and 9M Comparable Operating Earnings climbed +6.4% to $1,271M. Q3 GAAP EPS of $(0.36) reflects a $475M non-cash U.K. pension buy-out (permanently eliminating UK pension risk), while Comparable Diluted EPS grew +6.8% to $1.10.",
        "**Normalized $1.0B–$1.7B FCF Powers Buyback Flywheel, Tempered by Rates & Working Capital:** Seasonal + aluminum working-capital build (-$1,228M in 9M26) unwinds in Q4 (supporting $1,028M FY26E GAAP FCF vs. >$900M guidance and >=$800M shareholder returns), yet 4.94% 10Y Treasuries, $1.27B off-balance-sheet AR factoring, and Mar 2027 1.50% EUR note refinancing cap near-term multiple expansion.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, bullet_char="■", size=8.6)

    # Page 1 Figure 1 (compact height so Page 1 stays tight!)
    add_chart(
        doc,
        "chart_01_stock_price_performance.png",
        "Figure 1 — Ball Corporation (NYSE: BALL) 24-Month Share Price vs. S&P 500 & XLB",
        "Yahoo Finance (yfinance) daily closes through 2026-11-27; Equity Research $73.50 target [ASSUMPTION].",
        width_in=4.55,
    )

    # Page 1 Financial Summary Table (FY2024A–FY2028E)
    is_d = snap["is"]; cf_d = snap["cf"]; bs_d = snap["bs"]
    p1_idxs = [0, 1, 3, 4, 5]  # FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Metric ($M, except per-share)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Net Sales (Continuing Ops)"] + [fmt_c(is_d["NetSales"][i]) for i in p1_idxs],
        ["Net Sales YoY Growth %"] + [fmt_p(is_d["YoY"][i]) for i in p1_idxs],
        ["Adjusted EBITDA (Ex-BCA, SBC Exp.)"] + [fmt_c(is_d["Adj_EBITDA"][i]) for i in p1_idxs],
        ["Adjusted EBITDA Margin %"] + [fmt_p(is_d["Adj_EBITDA_Mgn"][i]) for i in p1_idxs],
        ["GAAP Diluted EPS (Continuing Ops)"] + [fmt_d2(is_d["EPS_Cont_GAAP"][i]) for i in p1_idxs],
        ["Comparable Diluted EPS (Non-GAAP)"] + [fmt_d2(is_d["EPS_Comparable"][i]) for i in p1_idxs],
        ["Levered Free Cash Flow (CFO − CapEx)"] + [fmt_c(cf_d["LeveredFCF"][i]) for i in p1_idxs],
        ["Net Debt / Adjusted EBITDA"] + [fmt_m(bs_d["NetDebt_EBITDA"][i]) for i in p1_idxs],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.55, 0.90, 0.90, 0.90, 0.90, 0.95],
        right_align_from=1,
        bold_rows={0, 2, 5, 6},
        font_size=7.9,
        caption="Table 1 — Ball Corporation Continuing Operations Financial Summary (FY2024A–FY2028E)",
        source="Ball FY2025 Form 10-K, Q3 2026 Form 10-Q, & BALL_Financial_Model_2026-11-30.xlsx (FY26E–FY28E [ASSUMPTION]).",
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Table of Contents", level=1)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(10)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body(doc, "Note: All page numbers and table of contents entries update automatically upon document field refresh / PDF rendering. All financial figures reconcile to BALL_Financial_Model_2026-11-30.xlsx (1,164 live Excel formulas; zero errors).", size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, SCENARIO SUMMARY & RISK FRAMEWORK
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "1. Investment Thesis & Risk/Reward Overview", level=1)
    add_body(
        doc,
        "We initiate coverage of **Ball Corporation (NYSE: BALL)** with a **Hold** rating and a **12-month Price Target of $73.50** "
        "(raw blended valuation: $73.52), representing **+9.6% price upside** (+10.8% total return including the $0.80/share / 1.2% annual dividend) "
        "from the November 27, 2026 closing price of **$67.05**. Our investment call balances genuine admiration for Ball's post-Aerospace strategic "
        "transformation—anchored by unmatched global aluminum beverage can scale, improving European and South American momentum, permanent UK pension "
        "de-risking, and disciplined capital allocation—against an already full valuation multiple (**11.56x LTM Adjusted EBITDA**, a 3.0x premium to "
        "the 10-peer global rigid packaging median of 8.57x and 2.4x–2.6x above direct rival Crown Holdings `CCK`)."
    )
    add_heading_styled(doc, "Four Core Pillars of Our Investment View", level=2)
    pillars = [
        "**Pillar 1 — Pure-Play Aluminum Packaging Leadership & Secular Substrate Shift:** Following the February 16, 2024 $5.60B sale of Ball Aerospace to BAE Systems, Ball is the only large-cap, investment-scale pure-play aluminum packaging company globally. Infinitely recyclable aluminum cans (~70%–98% regional recovery vs. <30% U.S. PET plastic) are taking structural share across Europe (EU PPWR/DRS), South America, and specialty beverage categories (Red Bull rose from 8% to 11% of Ball sales FY23–FY25). Q3 2026 global aluminum packaging shipments grew +4.7% YoY following +4.1% in FY2025.",
        "**Pillar 2 — Aluminum Pass-Through Distortion Masks Conversion Margin Resilience:** Contractual LME aluminum and U.S. Midwest Premium pass-through added $1,547M to 9M 2026 cost of sales (+20.1% sales growth to $11,788M), mechanically diluting percentage margins. Underneath the optical noise, 9M 2026 Comparable Operating Earnings still expanded +6.4% YoY to $1,271M. As aluminum normalizes in FY2027E and Millersburg, OR start-up drag fades, we model Adjusted EBITDA margins recovering from 14.0% (FY26E) to 16.6% (FY30E).",
        "**Pillar 3 — Disciplined Capital Allocation Flywheel ($1.0B–$1.7B Annual FCF):** CapEx has normalized from $1.65B (FY22) to $474M (FY25) and a disciplined ~$610M–$642M/yr (FY26E–FY30E) focused on customer-backed growth lines (Millersburg OR, Baruth Germany, Uttar Pradesh India) and bolt-on M&A (Florida Can, Benepack Europe). Normalized Levered FCF funds $600M–$1,050M/yr in share repurchases plus 5% annual dividend growth while deleveraging Net Debt/Adjusted EBITDA organically from 2.60x (FY26E) to 1.45x (FY30E).",
        "**Pillar 4 — Balanced Risk/Reward at $67.05 (+43.7% Off 52-Week Low):** With 10-year Treasury yields at 4.94% (`^TNX`) driving an 8.24% gross-cap WACC, our Bear/Base/Bull probability-weighted expected value is **$71.03** (+5.9%) alongside our **$73.50** blended target (+9.6%). Pullbacks below **$63.00** (unlocking >= +15% upside) or a faster-than-modeled North American margin inflection would warrant upgrading to Buy.",
    ]
    for pil in pillars:
        add_bullet(doc, pil, bullet_char="■")

    add_chart(
        doc,
        "chart_18_bear_base_bull_scenarios.png",
        "Figure 2 — Bear / Base / Bull Scenario Valuation & Probability-Weighted Expected Value",
        "BALL_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 & INDUSTRY ANALYSIS (Task 1 Prose Verbatim + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "2. Company 101, Management & Industry Deep Dive", level=1)

    res_text = RESEARCH_MD.read_text(encoding="utf-8")
    # Split Task 1 by level-2 sections `## 1.` .. `## 9.` (skip TOC & Section 10 Data Sources which goes into Appendix B)
    sec_splits = re.split(r"(?m)^(?=## \d+\.\s)", res_text)
    chart_after_sec = {
        "## 1. Company Overview": [
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Consolidated Net Sales by Reportable Segment (FY2024A–FY2030E)", "Ball FY2025 10-K Note 3, Q3 2026 10-Q Note 3, & Revenue Model [ASSUMPTION]."),
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Net Sales by Geographic Area (FY2024A–FY2030E)", "Ball FY2025 10-K Note 3 & Revenue Model [ASSUMPTION]."),
        ],
        "## 3. Management Team": [
            ("chart_17_institutional_ownership.png", "Figure 5 — Principal Institutional Shareholders (>5% Beneficial Owners — 2026 DEF 14A)", "Ball Corporation 2026 DEF 14A (filed 2026-03-17)."),
        ],
        "## 5. Customers": [
            ("chart_07_customer_concentration.png", "Figure 6 — Top-3 Customer Concentration Trend (FY2023A–FY2025A)", "Ball Corporation FY2025 Form 10-K Note 3 (filed 2026-02-19)."),
        ],
        "## 6. Industry Overview": [
            ("chart_06_aluminum_passthrough_vs_margins.png", "Figure 7 — Aluminum Futures (ALI=F, 2023–2026): Pass-Through Revenue & Working-Capital Driver", "Yahoo Finance (yfinance ALI=F) daily closes through 2026-11-27."),
        ],
        "## 8. Market Opportunity": [
            ("chart_16_regional_per_capita_tam.png", "Figure 8 — Global Per-Capita Aluminum Can Penetration Runway", "Industry benchmarks (CMI / Metal Packaging Europe) & Equity Research estimates [ASSUMPTION]."),
        ],
    }

    for blk in sec_splits:
        first_ln = blk.splitlines()[0].strip() if blk.splitlines() else ""
        if not re.match(r"^## [1-9]\.\s", first_ln):
            continue
        # Remove trailing footer marker if any
        lines = [l for l in blk.splitlines() if not l.strip().startswith("*DRAFT — FOR INTERNAL")]
        render_markdown_section(doc, lines)
        for prefix, ch_list in chart_after_sec.items():
            if first_ln.startswith(prefix):
                for cfn, ccap, csrc in ch_list:
                    add_chart(doc, cfn, ccap, csrc)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "3. Financial Analysis, Projection Assumptions & Scenarios", level=1)
    add_body(
        doc,
        "Our integrated 3-statement financial model (`BALL_Financial_Model_2026-11-30.xlsx`) models **pure-play continuing operations** "
        "post-Aerospace across **FY2024A, FY2025A, LTM Q3 2026A, and FY2026E–FY2030E** with **1,164 live Excel formulas**, zero hardcoded "
        "projection outputs, and Balance Sheet / Cash Flow / Geographic reconciliation checks equal to **$0.00** in every historical and "
        "projected period across Bear, Base, and Bull scenarios. Stock-Based Compensation ($28M in FY25; $32M–$40M projected) is strictly "
        "expensed inside SG&A and never added back to Adjusted EBITDA or DCF Unlevered Free Cash Flow."
    )

    # 3.1 Revenue Trajectory & Aluminum Pass-Through
    add_heading_styled(doc, "3.1 Revenue Trajectory & Segment Modeling Assumptions [ASSUMPTION]", level=2)
    add_body(
        doc,
        "Consolidated continuing-operations net sales grew +10.8% YoY in FY2025 to **$13,161M** (+4.1% global aluminum packaging shipments plus "
        "higher aluminum prices and the Feb 2025 Florida Can acquisition) and accelerated +20.1% YoY in 9M 2026 to **$11,788M** (LTM Q3 2026: **$15,135M**). "
        "In **FY2026E**, we project net sales of **$15,496M (+17.7% YoY)**—reflecting ~+13.5% contractual aluminum pass-through inflation plus ~+4.2% organic "
        "volume growth and the Jan 2026 Benepack Europe acquisition. In **FY2027E**, as LME/Midwest Premium metal costs normalize ~-3.0%, headline net sales "
        "grow modestly (**+1.0% to $15,649M**) even as underlying global unit shipments expand +3.5%–4.0%. From **FY2028E to FY2030E**, with metal prices "
        "assumed stable, consolidated revenue compounds cleanly at **+3.6%–3.7% annually** to **$17,421M** (FY25A–30E CAGR: **5.77%**), led by BPEMEA "
        "(+4.6%–4.8% on Baruth, Germany and Uttar Pradesh, India ramps), BPSA (+3.8%–4.0%), Other/PHC (+4.0%), and BPNCA (+2.8%)."
    )
    add_chart(
        doc,
        "chart_02_revenue_and_growth.png",
        "Figure 9 — Pure-Play Continuing Operations Net Sales & YoY Growth (FY2024A–FY2030E)",
        "Ball FY2025 10-K, Q3 2026 10-Q, & Income Statement tab [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_05_segment_operating_earnings.png",
        "Figure 10 — Segment Comparable Operating Earnings & Consolidated Margin (Non-GAAP CODM)",
        "Ball FY2025 10-K Note 3, Q3 2026 10-Q Note 3, & Revenue Model tab [ASSUMPTION].",
    )

    # 3.2 Margins, Profitability & GAAP vs. Non-GAAP Reconciliation
    add_heading_styled(doc, "3.2 Margin Expansion, UK Pension Buy-Out & GAAP vs. Non-GAAP Bridge", level=2)
    add_body(
        doc,
        "Explicitly separating GAAP and Non-GAAP metrics is essential for Ball in FY2026E. On a GAAP basis, Q3 2026 operating income was depressed by "
        "**$482M** ($515M in 9M 2026) of *Business consolidation and other activities*—principally a **$475M non-cash pension settlement charge** upon "
        "completing a full buy-out of Ball's U.K. defined benefit pension plan (reclassifying cumulative actuarial losses out of AOCI into the P&L with "
        "zero cash outflow, permanently removing UK pension volatility). Consequently, FY2026E GAAP EBIT prints at **$994M** (6.4% margin; GAAP Continuing "
        "Diluted EPS **$2.27**), whereas Adjusted Operating Income (ex-BCA, SBC expensed) rises +9.6% YoY to **$1,524M**, Adjusted EBITDA reaches **$2,170M** "
        "(14.0% margin), and Non-GAAP Comparable Diluted EPS increases **+14.5% YoY to $4.09** (aligned with management's '10-plus percent' guidance)."
    )
    add_body(
        doc,
        "Beginning in **FY2027E**, as the UK pension settlement rolls off (BCA normalizes to $20M–$25M/yr of routine footprint optimization), Millersburg OR "
        "start-up costs end, aluminum pass-through normalizes, and **Ball Business System (BBS)** lean manufacturing lowers Cost of Sales (excl. D&A) from "
        "82.1% (FY26E) to **79.8% (FY30E)** while SG&A scales from 3.9% to **3.6%**, Adjusted EBITDA expands at a **7.5% 5-year CAGR** from $2,012M (FY25A) "
        "to **$2,892M in FY2030E** (**16.6% margin**, +130 bps vs. FY25A and +260 bps vs. FY26E). Combined with ~3.5%–4.5% annual share-count contraction, "
        "Comparable Diluted EPS compounds at a **15.2% 5-year CAGR** from $3.57 (FY25A) to **$7.24 in FY2030E**."
    )
    add_chart(
        doc,
        "chart_08_gross_and_conversion_margins.png",
        "Figure 11 — Gross Margin (Excl. vs. Incl. D&A) & GAAP Operating Margin Trajectory (FY2024A–FY2030E)",
        "Ball FY2025 10-K, Q3 2026 10-Q, & Income Statement tab [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_09_ebitda_and_margin_trajectory.png",
        "Figure 12 — Adjusted EBITDA & Margin Expansion (SBC Strictly Expensed, FY2024A–FY2030E)",
        "Ball FY2025 10-K, Q3 2026 10-Q, & Income Statement tab [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_10_eps_gaap_vs_comparable.png",
        "Figure 13 — GAAP Continuing Operations vs. Non-GAAP Comparable Diluted EPS (FY2024A–FY2030E)",
        "Ball FY2025 10-K, Form 8-K Earnings Releases, & Income Statement tab [ASSUMPTION].",
    )

    # 3.3 Cash Flow, CapEx Normalization, Working Capital & Factoring
    add_heading_styled(doc, "3.3 Cash Flow Conversion, CapEx Discipline & Working-Capital Transparency", level=2)
    add_body(
        doc,
        "Ball's cash generation exhibits stark intra-year seasonality: Northern Hemisphere summer beverage demand builds receivables and aluminum inventory "
        "through Q3 (driving 9M 2026 working-capital outflow of -$1,228M and 9M CFO of just $20M, mirroring 9M 2025 CFO of $51M), followed by a massive Q4 "
        "collection unwind (Q4 2025 alone generated **$1,211M** of CFO!). In FY2026E, we project **$1,648M** in CFO less **$620M** in CapEx (4.0% of sales, "
        "reflecting Millersburg, Baruth, and Uttar Pradesh growth investments) = **$1,028M GAAP Levered FCF** (comfortably exceeding management's '> $900M' "
        "guidance). As growth CapEx moderates from 4.1% of sales (FY27E) toward maintenance levels of **3.5% of sales (~0.83x D&A)** by FY2030E, annual "
        "Levered FCF expands monotonically to **$1,241M (FY27E), $1,443M (FY28E), $1,562M (FY29E), and $1,703M (FY30E — 9.8% FCF margin)**."
    )
    add_body(
        doc,
        "**Off-Balance-Sheet AR Factoring & Supplier Finance Audit:** Institutional diligence requires transparent scrutiny of Ball's negative Net Working "
        "Capital (-$582M at YE 2025; -$39M modeled YE 2026E). Per Q3 2026 Form 10-Q Notes 7 and 8, Ball maintains **$1.71B** in regional true-sale accounts "
        "receivable factoring programs ($438M unused -> **~$1.27B factored off-balance-sheet**; $33M factoring expense in 9M 2026) and **$253M** of confirmed "
        "supplier finance obligations inside Accounts Payable (trimmed conservatively from $424M at YE 2025). Our model conservatively moderates YE DPO from "
        "153.5 days (FY25A) down to **132–133 days** across FY26E–FY30E while assuming disciplined DSO (64d -> 62d) and DIO (60d -> 56d) under BBS."
    )
    add_chart(
        doc,
        "chart_11_fcf_and_capex_normalization.png",
        "Figure 14 — Operating Cash Flow, Disciplined CapEx & Levered Free Cash Flow (FY2024A–FY2030E)",
        "Ball FY2025 10-K, Q3 2026 10-Q, & Cash Flow Statement tab [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_15_working_capital_and_factoring.png",
        "Figure 15 — Working Capital Efficiency & Negative Cash Conversion Cycle (DSO / DIO / DPO)",
        "Ball FY2025 10-K, Q3 2026 10-Q Notes 7–8, & Balance Sheet tab [ASSUMPTION].",
    )

    # 3.4 Capital Allocation Flywheel & Balance Sheet Deleveraging
    add_heading_styled(doc, "3.4 Capital Allocation Flywheel, Debt Maturities & Credit Profile", level=2)
    add_body(
        doc,
        "Post-Aerospace, Ball has institutionalized a shareholder-friendly capital allocation waterfall: (1) fund high-ROIC maintenance and customer-backed "
        "growth CapEx (~$610M–$642M/yr), (2) maintain an investment-grade-like credit profile (~2.5x–2.8x Net Debt/EBITDA target; currently rated Ba1/BB+), "
        "and (3) return virtually all residual free cash flow via share repurchases and a growing dividend. We model **$811M** of FY2026E capital returns "
        "($600M buybacks + $211M dividends — matching management's '>=$800M' guidance), ramping to **$1,015M–$1,275M/yr** across FY2027E–FY2030E, reducing "
        "weighted-average diluted shares from 308.2M (FY24A) to **225.7M by FY2030E (-26.8%)** while simultaneously lowering Gross Debt from $7,284M (Q3 2026) "
        "to **$5,136M (1.45x Net Debt/Adj. EBITDA)** by FY2030E. Ball's debt maturity ladder is well staggered following the November 2025 $3.5B credit-facility "
        "refinancing (maturing Nov 2030; $1.84B undrawn revolver availability), with the sole near-term maturity being **$623M of 1.50% EUR senior notes due "
        "March 2027** (reflected in our rising 4.35% -> 4.90% effective interest-rate forecast)."
    )
    add_chart(
        doc,
        "chart_12_capital_allocation_flywheel.png",
        "Figure 16 — Post-Aerospace Capital Return Flywheel: Share Repurchases, Dividends & Share Count",
        "Ball FY2025 10-K, Q3 2026 10-Q, & Cash Flow / Income Statement tabs [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_13_balance_sheet_deleveraging.png",
        "Figure 17 — Balance Sheet Leverage & Organic Deleveraging Path (FY2024A–FY2030E)",
        "Ball FY2025 10-K, Q3 2026 10-Q Note 15, & Balance Sheet tab [ASSUMPTION].",
    )
    add_chart(
        doc,
        "chart_14_debt_maturity_profile.png",
        "Figure 18 — Principal Debt Maturity Profile as of September 30, 2026 ($7.33B Face Value)",
        "Ball Corporation Q3 2026 Form 10-Q Note 15 (filed 2026-11-03).",
    )

    # 3.5 Scenario Drivers Table
    add_heading_styled(doc, "3.5 Bear / Base / Bull Operating Scenario Comparison", level=2)
    sc_tbl_hdrs = ["Scenario Parameter / Output", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"]
    sc_tbl_rows = [
        ["Scenario Probability Weight [ASSUMPTION]", "25%", "55%", "20%"],
        ["FY2025A–FY2030E Net Sales CAGR", "3.15%", "5.77%", "7.52%"],
        ["FY2030E Consolidated Net Sales ($M)", "$15,366", "$17,421", "$18,915"],
        ["FY2030E Cost of Sales (excl. D&A) % of Sales", "81.2%", "79.8%", "79.0%"],
        ["FY2030E Adjusted EBITDA Margin %", "14.60%", "16.60%", "17.70%"],
        ["Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", "2.00% / 9.0x", "2.50% / 10.0x", "3.00% / 11.0x"],
        ["Applied FY2027E Rigid Packaging Comps Multiple", "9.00x", "9.75x", "10.50x"],
        ["DCF Perpetuity / DCF Exit / Comps Implied Prices", "$41.73 / $40.50 / $43.61", "$80.21 / $71.13 / $62.54", "$113.47 / $96.89 / $78.57"],
        ["Blended 50/25/25 Implied Share Price", "$41.89 (-37.5%)", "$73.52 (+9.7% raw; $73.50)", "$100.60 (+50.0%)"],
    ]
    add_styled_table(
        doc, sc_tbl_hdrs, sc_tbl_rows,
        col_widths=[2.75, 1.45, 1.45, 1.45],
        right_align_from=1, bold_rows={8}, highlight_rows={8}, font_size=8.0,
        caption="Table 2 — Bear, Base & Bull Scenario Drivers and Implied Valuations",
        source="BALL_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; BS Check = $0.00 in all 3 cases) [ASSUMPTION].",
    )

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Full WACC, DCF, Sensitivities, Comps, Football Field)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)

    val_text = VALUATION_MD.read_text(encoding="utf-8")
    val_splits = re.split(r"(?m)^(?=## \d+\.\s)", val_text)
    val_charts = {
        "## 2. Discounted Cash Flow": [
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge Waterfall", "BALL_Financial_Model_2026-11-30.xlsx (DCF & WACC tabs) [ASSUMPTION]."),
        ],
        "## 3. Two-Way Live DCF Sensitivity": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 20 — 5×5 DCF Perpetuity Sensitivity Heatmap (WACC vs. Terminal Growth g)", "BALL_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT grid) [ASSUMPTION]."),
        ],
        "## 4. Comparable Company Analysis": [
            ("chart_30_peer_multiples_comparison.png", "Figure 21 — Global Rigid Packaging Comps: LTM EV/EBITDA vs. EBITDA Margin", "Yahoo Finance (yfinance) live close 2026-11-27 & Comparable Companies tab."),
        ],
        "## 5. Valuation Reconciliation": [
            ("chart_32_valuation_football_field.png", "Figure 22 — Ball Corporation (NYSE: BALL) Valuation Football Field Summary", "BALL_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION]."),
        ],
    }

    for blk in val_splits:
        first_ln = blk.splitlines()[0].strip() if blk.splitlines() else ""
        if not re.match(r"^## [1-6]\.\s", first_ln):
            continue
        lines = [l for l in blk.splitlines() if not l.strip().startswith("*DRAFT — FOR INTERNAL")]
        render_markdown_section(doc, lines)
        for prefix, ch_list in val_charts.items():
            if first_ln.startswith(prefix):
                for cfn, ccap, csrc in ch_list:
                    add_chart(doc, cfn, ccap, csrc)

    # =========================================================================
    # APPENDIX A: COMPLETE INTEGRATED 3-STATEMENT MODEL TABLES (FY2024A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix A: Complete Integrated Financial Model Tables", level=1)
    p_hdrs = ["Line Item ($M, except per-share)"] + snap["periods_flow"]
    col_w9 = [2.10] + [0.625]*8

    # Table A1: Income Statement
    is_rows = [
        ["Net Sales (Continuing Ops)"] + [fmt_c(v) for v in is_d["NetSales"]],
        ["Cost of Sales (excl. D&A)"] + [fmt_c(v) for v in is_d["COGS_exDA"]],
        ["Gross Profit (excl. D&A)"] + [fmt_c(v) for v in is_d["GrossProfit_exDA"]],
        ["Gross Margin % (excl. D&A)"] + [fmt_p(v) for v in is_d["GrossMargin_exDA"]],
        ["Depreciation & Amortization"] + [fmt_c(v) for v in is_d["DA"]],
        ["SG&A (incl. SBC & Factoring)"] + [fmt_c(v) for v in is_d["SGA"]],
        ["Business Consolidation & Other"] + [fmt_c(v) for v in is_d["BCA"]],
        ["Operating Income (GAAP EBIT)"] + [fmt_c(v) for v in is_d["GAAP_EBIT"]],
        ["Net Interest & Refi Expense"] + [fmt_c(is_d["InterestIncome"][i] - is_d["InterestExpense"][i] - is_d["DebtRefi"][i]) for i in range(8)],
        ["Earnings Before Taxes (EBT)"] + [fmt_c(v) for v in is_d["EBT"]],
        ["Income Tax Provision"] + [fmt_c(v) for v in is_d["Tax"]],
        ["Equity in Affiliates, Net"] + [fmt_c(v) for v in is_d["EquityAffiliates"]],
        ["Earnings from Continuing Ops"] + [fmt_c(v) for v in is_d["ContOpsNI"]],
        ["Discontinued Ops (Aerospace)"] + [fmt_c(v) for v in is_d["DiscOpsNI"]],
        ["Net Earnings Attr. to BALL"] + [fmt_c(v) for v in is_d["Ball_NI"]],
        ["Adjusted EBITDA (Ex-BCA, SBC Exp.)"] + [fmt_c(v) for v in is_d["Adj_EBITDA"]],
        ["Adjusted EBITDA Margin %"] + [fmt_p(v) for v in is_d["Adj_EBITDA_Mgn"]],
        ["Diluted Shares Outstanding (M)"] + [f"{float(v):.1f}" for v in is_d["DilutedShares"]],
        ["GAAP Diluted EPS (Cont. Ops)"] + [fmt_d2(v) for v in is_d["EPS_Cont_GAAP"]],
        ["Comparable Diluted EPS (Non-GAAP)"] + [fmt_d2(v) for v in is_d["EPS_Comparable"]],
    ]
    add_styled_table(
        doc, p_hdrs, is_rows, col_widths=col_w9, right_align_from=1,
        bold_rows={0, 2, 7, 12, 14, 15, 19}, highlight_rows={15, 19}, font_size=7.0,
        caption="Table A1 — Consolidated Income Statement (Pure-Play Continuing Operations, FY2024A–FY2030E)",
        source="Ball FY2025 10-K, Q3 2026 10-Q, & BALL_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION].",
    )

    # Table A2: Cash Flow Statement
    cf_rows = [
        ["Cash from Operations (CFO)"] + [fmt_c(v) for v in cf_d["CFO"]],
        ["Capital Expenditures"] + [fmt_c(v) for v in cf_d["CapEx"]],
        ["Cash from Investing (CFI)"] + [fmt_c(v) for v in cf_d["CFI"]],
        ["Net Debt Issuance / (Repay)"] + [fmt_c(v) for v in cf_d["NetDebt"]],
        ["Share Repurchases"] + [fmt_c(v) for v in cf_d["Buybacks"]],
        ["Common Dividends Paid"] + [fmt_c(v) for v in cf_d["Dividends"]],
        ["Cash from Financing (CFF)"] + [fmt_c(v) for v in cf_d["CFF"]],
        ["Ending Cash & Equivalents"] + [fmt_c(v) for v in cf_d["EndCash"]],
        ["Levered FCF (CFO − CapEx)"] + [fmt_c(v) for v in cf_d["LeveredFCF"]],
        ["Levered FCF Margin %"] + [fmt_p(v) for v in cf_d["FCFMargin"]],
        ["Total Shareholder Returns"] + [fmt_c(v) for v in cf_d["TotalCapReturn"]],
    ]
    add_styled_table(
        doc, p_hdrs, cf_rows, col_widths=col_w9, right_align_from=1,
        bold_rows={0, 7, 8, 10}, highlight_rows={8}, font_size=7.0,
        caption="Table A2 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2024A–FY2030E)",
        source="Ball FY2025 10-K, Q3 2026 10-Q, & BALL_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].",
    )

    # Table A3: Balance Sheet & Credit Metrics
    bs_hdrs = ["Balance Sheet Item ($M)"] + snap["periods_bs"]
    bs_rows = [
        ["Cash & Cash Equivalents"] + [fmt_c(v) for v in bs_d["Cash"]],
        ["Receivables, Net"] + [fmt_c(v) for v in bs_d["Receivables"]],
        ["Inventories, Net"] + [fmt_c(v) for v in bs_d["Inventories"]],
        ["Total Current Assets"] + [fmt_c(v) for v in bs_d["TotalCurrentAssets"]],
        ["Property, Plant & Equip., Net"] + [fmt_c(v) for v in bs_d["PPE"]],
        ["Total Assets"] + [fmt_c(v) for v in bs_d["TotalAssets"]],
        ["Accounts Payable"] + [fmt_c(v) for v in bs_d["AP"]],
        ["Total Current Liabilities"] + [fmt_c(v) for v in bs_d["TotalCurrentLiab"]],
        ["Total Liabilities"] + [fmt_c(v) for v in bs_d["TotalLiab"]],
        ["Total Equity (incl. NCI)"] + [fmt_c(v) for v in bs_d["TotalEquity"]],
        ["Balance Sheet Check (A−L−E)"] + [fmt_d2(v) for v in bs_d["Check"]],
        ["Total Carrying Gross Debt"] + [fmt_c(v) for v in bs_d["GrossDebt"]],
        ["Net Debt (Gross Debt − Cash)"] + [fmt_c(v) for v in bs_d["NetDebt"]],
        ["Net Debt / Adjusted EBITDA"] + [fmt_m(v) for v in bs_d["NetDebt_EBITDA"]],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, col_widths=col_w9, right_align_from=1,
        bold_rows={5, 8, 9, 10, 12, 13}, highlight_rows={10, 13}, font_size=7.0,
        caption="Table A3 — Consolidated Balance Sheet & Leverage Summary (FY2024A–FY2030E)",
        source="Ball FY2025 10-K, Q3 2026 10-Q, & BALL_Financial_Model_2026-11-30.xlsx (Balance Sheet tab; Balance Check = $0.00) [ASSUMPTION].",
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    doc.add_page_break()
    add_heading_styled(doc, "Appendix B: Data Sources & References", level=1)
    add_body(doc, "All historical financial metrics, segment disclosures, debt schedules, working-capital footnotes, and governance facts in this draft report were extracted directly from primary SEC EDGAR filings and live market data feeds as of November 27, 2026:")

    filing_urls = json.loads((DATA_DIR / "sec_filing_urls.json").read_text())
    ref_items = [
        ("FY2025 Form 10-K (Period Ended Dec 31, 2025; Filed 2026-02-19)", filing_urls["fy2025_10k"]["url"]),
        ("Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; Filed 2026-11-03)", filing_urls["q3_2026_10q"]["url"]),
        ("Q2 2026 Form 10-Q (Period Ended Jun 30, 2026; Filed 2026-08-04)", filing_urls["q2_2026_10q"]["url"]),
        ("Q1 2026 Form 10-Q (Period Ended Mar 31, 2026; Filed 2026-05-05)", filing_urls["q1_2026_10q"]["url"]),
        ("2026 Definitive Proxy Statement — DEF 14A (Filed 2026-03-17)", filing_urls["def14a_2026"]["url"]),
        ("Form 8-K — Q3 2026 Earnings Release & Baruth, Germany Plant (Filed 2026-11-03)", filing_urls["8k_20261103_121661"]["url"]),
        ("Form 8-K — BPNCA & BPEMEA Segment President Appointments (Filed 2026-10-19)", filing_urls["8k_20261019_116918"]["url"]),
        ("Form 8-K — Board Appointments: Nicosia & Buck (Filed 2026-09-09)", filing_urls["8k_20260909_106140"]["url"]),
        ("Form 8-K — FY2025 & Q4 2025 Earnings Release (Filed 2026-02-03)", filing_urls["8k_20260203_000039"]["url"]),
        ("Form 8-K — $3.5B Senior Secured Credit Facilities Refinancing (Filed 2025-11-26)", filing_urls["8k_20251126_116089"]["url"]),
        ("Form 8-K — CEO (Ron Lewis), Independent Chair & CFO Transitions (Filed 2025-11-10)", filing_urls["8k_20251110_000051"]["url"]),
        ("SEC EDGAR XBRL Companyfacts API — Ball Corporation (CIK 0000009389)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000009389.json"),
    ]
    for label, url in ref_items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• ")
        r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True; r.font.color.rgb = C_NAVY
        add_hyperlink(p, label, url)

    add_bullet(doc, "**Market Data & Peer Comparables (As of 2026-11-27 Close):** Yahoo Finance (`yfinance`) daily price histories (`BALL`, `^GSPC`, `XLB`, `^TNX`, `ALI=F`) and live trading financials for 10 active global rigid packaging peers (`CCK`, `AMBP`, `AMCR`, `SLGN`, `GPK`, `SON`, `OI`, `PKG`, `IP`, `SW`).")
    add_bullet(doc, "**Internal Integrated Financial Model:** `research/companies/BALL/models/BALL_Financial_Model_2026-11-30.xlsx` (9 tabs, 1,164 live formulas, verified via LibreOffice recalculation, `validate_dcf.py`, and `verify_coverage.py`).")

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)
    # =========================================================================
    add_heading_styled(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    disclosures = [
        "**Draft Status — Internal Review Only:** This document is a **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY** prepared for internal research workflow review and has NOT been approved for external publication, client distribution, or solicitation. All views, projections, target prices, and ratings remain subject to supervisory review and final sign-off.",
        "**Not Investment Advice or Solicitation:** Nothing in this draft report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to buy or sell any financial instrument. Investors should conduct independent due diligence and consult qualified financial, legal, and tax advisors prior to making any investment decision.",
        "**Forward-Looking Assumptions & Methodology Disclosures:** All forward financial projections, scenario weights, WACC inputs (ERP, marginal cost of debt), terminal growth rates, and peer valuation multiples represent explicit analyst estimates tagged `[ASSUMPTION]` and are subject to material uncertainty. Any third-party industry benchmarks not directly verifiable in SEC filings are explicitly marked `[ASSUMPTION]` or `[UNSOURCED]`. Historical financial figures are sourced exclusively from Ball Corporation's SEC EDGAR filings and live market data as of November 27, 2026. GAAP and Non-GAAP metrics (including Comparable Operating Earnings, Adjusted EBITDA, and Comparable Diluted EPS) are explicitly separated and reconciled; Stock-Based Compensation is treated strictly as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Standardized Rating System:** Buy (`>= +15.0%` expected 12-month price return), Hold (`-10.0%` to `+15.0%` expected 12-month price return), Sell (`<= -10.0%` expected 12-month price return). Ratings reflect absolute expected 12-month price performance relative to current market close ($67.05 as of 2026-11-27).",
    ]
    for disc in disclosures:
        add_bullet(doc, disc, bullet_char="▪", size=8.8)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    sign_data = [
        ["Lead Covering Analyst", "Supervisory / Compliance Review", "Draft Date"],
        ["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30"],
    ]
    for ri, srow in enumerate(sign_data):
        for ci, val in enumerate(srow):
            cell = sign_tbl.rows[ri].cells[ci]
            shade_cell(cell, SUBHDR_HEX if ri == 0 else "FFFFFF")
            set_cell_margins(cell, top=45, bottom=45, left=70, right=70)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.bold = True; r.font.color.rgb = C_NAVY if ri == 0 else C_DARK

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report to {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    build_docx()
