#!/usr/bin/env python3
"""
Task 5: Programmatically assemble the institutional Initiating Coverage Draft Report (.docx)
for Allison Transmission Holdings, Inc. (NYSE: ALSN) as of 2026-11-30 (Market Close: 2026-11-27).

Reads reconciled cached values directly from ALSN_Financial_Model_2026-11-30.xlsx (data_only=True),
incorporates Task 1 prose verbatim (converted cleanly to native Word styles with zero raw markdown tokens),
embeds all 23 300-DPI PNG charts (width <= 5.8"), adds clickable SEC EDGAR hyperlinks, and includes
mandatory Disclosures & Important Disclaimers.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
ALSN_DIR = REPO_ROOT / "research/companies/ALSN"
MODEL_PATH = ALSN_DIR / "models/ALSN_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ALSN_DIR / "reports/ALSN_Research_Document_2026-11-30.md"
VALUATION_MD = ALSN_DIR / "reports/ALSN_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ALSN_DIR / "reports/charts"
OUT_DOCX = ALSN_DIR / "reports/ALSN_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x3A)
RED_RGB = RGBColor(0xB0, 0x00, 0x20)


def set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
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


def set_table_borders(table, color="CCCCCC") -> None:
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


def add_hyperlink(paragraph, text: str, url: str, font_size: float = 9.0) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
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


def add_inline_markdown(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Parse **bold**, *italic*, `code`, and [label](url) cleanly into native Word runs with ZERO raw tokens."""
    # First replace inline backticks cleanly
    text = text.replace("`", "")
    # Tokenize links, bold, italic
    pattern = re.compile(r'(\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok:
            lbl, url = tok[1:-1].split("](", 1)
            add_hyperlink(p, lbl, url, font_size=font_size)
        elif tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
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


def add_heading_bar(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_heading("", level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.bold = True
    if level == 1:
        r.font.size = Pt(13)
        r.font.color.rgb = NAVY_RGB
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        p._p.get_or_add_pPr().append(pBdr)
    elif level == 2:
        r.font.size = Pt(11)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10)
        r.font.color.rgb = DARK_RGB


def add_body_para(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_markdown(p, text, font_size=font_size)


def add_bullet_para(doc: Document, text: str, symbol: str = "• ", font_size: float = 9.3, space_after: float = 3.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    sym = p.add_run(symbol)
    sym.font.name = "Calibri"
    sym.font.size = Pt(font_size)
    sym.bold = True
    sym.font.color.rgb = NAVY_RGB
    add_inline_markdown(p, text, font_size=font_size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    source_note: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for ci, htext in enumerate(headers):
        cell = hdr_row.cells[ci]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(htext)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = ri in highlight_rows
        bg = TOTAL_HEX if is_hl else (ZEBRA_HEX if ri % 2 == 1 else "FFFFFF")
        pad_v = 20 if font_size <= 7.3 else 32
        for ci, val in enumerate(rdata):
            cell = row.cells[ci]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if ci == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            clean_val = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_val)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            if is_hl or (ci == 0 and str(val).startswith("**")):
                r.bold = True
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for ci, w in enumerate(col_widths):
                row.cells[ci].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = SLATE_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_inches: float = 5.8) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(5)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r = cap_p.add_run(caption)
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.bold = True
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_inches, 5.9)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = SLATE_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split Task 1 Research Document by top-level '## N. TITLE' headings."""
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


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render clean markdown paragraphs, ### subheadings, bullets, and tables into DOCX."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_bar(doc, ln[4:].strip(), level=2)
            i += 1
            continue
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            # Markdown table
            headers = [c.strip().replace("**", "") for c in ln.strip("|").split("|")]
            i += 2
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                rvals = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                rows.append(rvals)
                i += 1
            add_styled_table(doc, headers, rows, font_size=7.8)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            cleaned = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet_para(doc, cleaned)
            i += 1
            continue
        add_body_para(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "-"
    return f"{v:,.0f}" if abs(v) >= 10 else f"{v:,.1f}"


def fmt_p(v) -> str:
    if v is None:
        return "-"
    return f"{v*100:.1f}%"


def fmt_x(v) -> str:
    if v is None:
        return "-"
    return f"{v:.1f}x"


def fmt_d(v) -> str:
    if v is None:
        return "-"
    return f"${v:,.2f}"


def build_docx() -> Path:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    doc = Document()

    # Configure compact institutional Letter margins (0.65" L/R, 0.55" T/B -> 7.2" text width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = False

        # Running Header
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN)  |  INITIATING COVERAGE  |  NOVEMBER 30, 2026")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = SLATE_RGB

        # Running Footer with Draft Banner + Dynamic Page X of Y
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.font.color.rgb = SLATE_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(7.5)
        r_pg.font.color.rgb = SLATE_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.5)
        fr2.font.color.rgb = SLATE_RGB
        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(7.5)
        r_num.font.color.rgb = SLATE_RGB
        add_field(r_num, "NUMPAGES")

    # Set default Normal style font to Calibri
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Alert Banner
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = banner_tbl.rows[0].cells[0]
    set_cell_shading(c0, WARN_HEX)
    set_cell_margins(c0, top=28, bottom=28, left=80, right=80)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.5)
    r0.bold = True
    r0.font.color.rgb = RED_RGB

    c1 = banner_tbl.rows[1].cells[0]
    set_cell_shading(c1, NAVY_HEX)
    set_cell_margins(c1, top=60, bottom=60, left=100, right=100)
    p1 = c1.paragraphs[0]
    p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("INITIATING COVERAGE   |   ")
    r1a.font.name = "Calibri"
    r1a.font.size = Pt(13)
    r1a.bold = True
    r1a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r1b = p1.add_run("ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN)")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(13)
    r1b.bold = True
    r1b.font.color.rgb = WHITE_RGB
    p1_sub = c1.add_paragraph()
    p1_sub.paragraph_format.space_before = Pt(2)
    p1_sub.paragraph_format.space_after = Pt(0)
    r1s = p1_sub.add_run("Industrials — Commercial Vehicle Propulsion & Off-Highway Drivetrain Systems  |  Report Date: November 30, 2026  |  Market Close: November 27, 2026")
    r1s.font.name = "Calibri"
    r1s.font.size = Pt(8.2)
    r1s.font.color.rgb = WHITE_RGB
    for r in banner_tbl.rows:
        r.cells[0].width = Inches(7.2)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)

    # Top Two-Column Grid: Rating Box + Analyst Block (Left) | Figure 1 Stock Chart (Right)
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    left_cell = top_tbl.rows[0].cells[0]
    right_cell = top_tbl.rows[0].cells[1]
    left_cell.width = Inches(3.15)
    right_cell.width = Inches(4.05)
    set_cell_shading(left_cell, ZEBRA_HEX)
    set_cell_margins(left_cell, top=55, bottom=55, left=75, right=75)
    set_cell_margins(right_cell, top=20, bottom=20, left=60, right=20)

    # Rating & Market Data lines in Left Cell
    curr_px = ws_val["C13"].value
    tgt_px = ws_val["C14"].value
    upside = ws_val["C15"].value
    mkt_cap = ws_val["C19"].value
    cur_ev = ws_val["C20"].value
    rating_txt = ws_val["C18"].value

    lp0 = left_cell.paragraphs[0]
    lp0.paragraph_format.space_after = Pt(3)
    lr_hdr = lp0.add_run(f"RATING: {rating_txt.upper()}   |   12M TARGET: ${tgt_px:.2f} ({upside*100:+.1f}%)")
    lr_hdr.font.name = "Calibri"
    lr_hdr.font.size = Pt(9.8)
    lr_hdr.bold = True
    lr_hdr.font.color.rgb = GREEN_RGB

    kv_items = [
        ("Current Share Price (2026-11-27):", f"${curr_px:.2f}"),
        ("12-Month Target Price:", f"${tgt_px:.2f} (Raw: ${ws_val['F10'].value:.2f})"),
        ("Implied 12M Total Return:", f"{ws_val['C17'].value*100:+.1f}% (incl. 1.0% Yield)"),
        ("52-Week Trading Range:", "$86.98 – $137.62"),
        ("Market Cap / Enterprise Value:", f"${mkt_cap/1000:.2f}B / ${cur_ev/1000:.2f}B"),
        ("Net Debt (Q3 26 Face) / Dil. Sh.:", "$3,540M / 83.00M"),
        ("Bear / Base / Bull Scenarios:", "$121.00 / $164.00 / $216.00"),
        ("FY27E EV/EBITDA / P/E (at Mkt):", f"{ws_comps['M26'].value:.1f}x / {ws_comps['N26'].value:.1f}x"),
        ("Prepared for Review By:", "[ANALYST NAME — REVIEW REQUIRED]"),
        ("Status / Review Date:", "DRAFT — INTERNAL REVIEW | 2026-11-30"),
    ]
    for k, v in kv_items:
        p = left_cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.bold = True
        rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(8.0)
        rv.font.color.rgb = DARK_RGB

    # Right Cell: Figure 1 Stock Price Chart
    rp0 = right_cell.paragraphs[0]
    rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp0.paragraph_format.space_after = Pt(1)
    rp0.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.72))
    rp_src = right_cell.add_paragraph()
    rp_src.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp_src.paragraph_format.space_after = Pt(0)
    rsr = rp_src.add_run("Figure 1: ALSN 24M Stock Performance vs. S&P 500 & XLI (Yahoo Finance, 2026-11-27)")
    rsr.font.name = "Calibri"
    rsr.font.size = Pt(7.0)
    rsr.italic = True
    rsr.font.color.rgb = SLATE_RGB

    # Section Bar below top grid
    bar2 = doc.add_table(rows=1, cols=1)
    bar2.alignment = WD_TABLE_ALIGNMENT.CENTER
    b2c = bar2.rows[0].cells[0]
    b2c.width = Inches(7.2)
    set_cell_shading(b2c, SUBHDR_HEX)
    set_cell_margins(b2c, top=26, bottom=26, left=80, right=80)
    b2p = b2c.paragraphs[0]
    b2p.paragraph_format.space_after = Pt(0)
    b2r = b2p.add_run("INITIATING COVERAGE — BUY ($164.00 PT) | HIGH-MARGIN VOCATIONAL FRANCHISE MEETS GLOBAL OFF-HIGHWAY SCALE & RAPID DELEVERAGING")
    b2r.font.name = "Calibri"
    b2r.font.size = Pt(8.6)
    b2r.bold = True
    b2r.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating at Buy with a $164.00 12M Price Target (+30.6% Upside; +31.6% Total Return).** At $125.60, ALSN trades at just 8.9x FY2027E GAAP EBITDA and 12.8x FY2027E GAAP Diluted EPS ($9.84)—a steep ~38% EV/EBITDA discount to the 10-peer industrial propulsion median (14.5x) despite top-quartile consolidated EBITDA margins (25.1% GAAP / 26.0% Adjusted in FY2027E). Our blended target weights 50% DCF Perpetuity ($178.15 at 8.43% WACC, 2.00% g), 25% DCF Exit Multiple ($155.18 at 9.0x FY31E EBITDA), and 25% Trading Comps ($145.85 at 10.0x FY27E EBITDA), supported by a strongly asymmetric $121 Bear vs. $216 Bull risk/reward.",
        "**Irreplaceable ~80% NA Vocational Automatic Moat & Record Q3 2026 Execution.** Legacy Allison Transmission delivered record Q3 2026 net sales of $881M (+27.1% YoY, including record $462M NA On-Highway) and 37.8% Non-GAAP Adjusted EBITDA margins (37.5% in 9M 2026). Over 90% of North American On-Highway volume operates under 3–5 year OEM LTAs with commodity pass-throughs, while recurring Service Parts, Support Equipment & Specialty represent ~21.3% of combined sales ($961M in 9M 2026) and Defense surged +44% YoY in 9M 2026 ($280M) backed by >$250M BAE Hägglunds and $67M U.S. Army Abrams awards.",
        "**Transformative $2.628B Dana Off-Highway Acquisition Doubles Scale with $120M Synergy Upside & Fast Deleveraging.** Closed January 1, 2026 at ~6.8x standalone EBITDA, Allison Off-Highway adds ~$2.72B in FY2026E global drivetrain and motion sales across 29 countries (14.0% Adj. EBITDA margin in 9M 2026) and lifted consolidated FY2026 guidance twice to $5,975M–$6,075M sales and $1,530M–$1,580M Adj. EBITDA. Strong cash generation ($850M–$900M FY26E Adj. FCF) already retired >$410M of debt in 9M 2026 ($300M revolver repaid to $0), driving Net Debt/EBITDA from 2.5x in FY26E below 1.5x by FY28E alongside $300M/yr buybacks [ASSUMPTION].",
        "**Key Risks Monitored Closely.** Principal downside risks include post-EPA-2027 North American truck build digestion, Dana Off-Highway integration and European restructuring execution, Agriculture/Industrial cyclicality, November 2027 UAW Local 933 collective bargaining renewal, and secular long-term BEV transition risk (mitigated by slow vocational BEV uptake and `eGen Power`/`eGen Flex` optionality).",
    ]
    for btxt in p1_bullets:
        add_bullet_para(doc, btxt, symbol="■ ", font_size=7.9, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (FY2023A-FY2028E)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdr = ["Financial Summary ($M, except $/sh)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Consolidated Net Sales ($M)"] + [fmt_m(ws_is.cell(5, c).value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_p(ws_is.cell(6, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(16, c).value) for c in p1_cols],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [fmt_m(ws_is.cell(34, c).value) for c in p1_cols],
        ["Adjusted EBITDA (Non-GAAP, $M)"] + [fmt_m(ws_is.cell(38, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_d(ws_is.cell(28, c).value) for c in p1_cols],
        ["Levered Free Cash Flow ($M)"] + [fmt_m(ws_cf.cell(31, c).value) for c in p1_cols],
        ["EV / GAAP EBITDA (x at $125.60)"] + [fmt_x(cur_ev / ws_is.cell(34, c).value) for c in p1_cols],
        ["P / E (GAAP Diluted at $125.60)"] + [fmt_x(curr_px / ws_is.cell(28, c).value) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows,
        col_widths=[2.40, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        highlight_rows={0, 4, 6},
        font_size=7.2,
        source_note="ALSN FY2025 Form 10-K, Q3 2026 Form 10-Q, Nov 2 2026 Guidance, internal draft model [ASSUMPTION]. 'A' = actual; 'E' = estimate."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "TABLE OF CONTENTS", level=1)
    toc_p = doc.add_paragraph()
    toc_run = toc_p.add_run()
    toc_run.font.name = "Calibri"
    toc_run.font.size = Pt(9.5)
    add_field(toc_run, 'TOC \\o "1-2" \\h \\z \\u')
    add_body_para(doc, "*Note: Table of Contents fields update automatically upon opening in Microsoft Word or rendering via LibreOffice.*", font_size=8.5)

    toc_roadmap = [
        ["Page 1", "Initiating Coverage Tearsheet — Rating Box, Stock Performance, Headline Bullets & Summary Financials"],
        ["Section 1", "Investment Thesis (5 Quantified Pillars) & Risk Matrix (12 Risks Across 4 Categories)"],
        ["Section 2", "Company 101 — Business Overview, History, Management & Governance, Products, GTM, Industry, Competition & TAM"],
        ["Section 3", "Financial Analysis, Projection Assumptions (FY2026E–FY2031E) & Bear / Base / Bull Scenarios"],
        ["Section 4", "Valuation Analysis — Gross-Cap WACC, EOY DCF, 5×5 Sensitivities, 10-Peer Comps, Football Field & Catalysts"],
        ["Appendix A", "Extended Financial Model Tables — Dana PPA Opening Adjustments, Debt Schedule & Non-GAAP Reconciliations"],
        ["Appendix B", "Data Sources & Primary Citations (Clickable SEC EDGAR & Market Data Hyperlinks)"],
        ["Appendix C", "Disclosures & Important Disclaimers (Mandatory Draft Notice & Analyst Review Sign-Off)"],
    ]
    add_styled_table(doc, ["Section", "Contents Overview"], toc_roadmap, col_widths=[1.2, 6.0], font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)
    add_body_para(
        doc,
        "We initiate coverage on **Allison Transmission Holdings, Inc. (NYSE: ALSN)** with a **Buy** rating and a **12-month Price Target of $164.00**, representing **+30.6% price upside** (+31.6% total return including the $1.24 FY2027E dividend) from the November 27, 2026 closing price of $125.60. Our constructive thesis rests on five falsifiable, model-backed investment pillars that we believe the market currently misprices due to near-term purchase-accounting noise and overly punitive ICE-drivetrain multiple compression."
    )

    pillars = [
        "**Pillar 1 — Unmatched ~80% North American Vocational Moat & Pricing Power:** Legacy Allison Transmission generated $2,474M in 9M 2026 net sales (+8.8% YoY), including record Q3 2026 net sales of $881M (+27.1% YoY) and 37.8% Non-GAAP Adjusted EBITDA margin (37.5% in 9M 2026). With >90% of North American On-Highway volume locked into 3–5 year OEM LTAs with commodity pass-through clauses and end-user fleets specifying 'Allison Automatic' to eliminate dry-clutch downtime, legacy Allison operates as a high-ROIC cash engine funding the combined enterprise.",
        "**Pillar 2 — Dana Off-Highway Doubles Global Scale at an Accretive 6.8x Entry Multiple with $120M Synergy Upside:** Closed January 1, 2026 for a final purchase price of $2,628M ($2,529M net of cash acquired), Allison Off-Highway adds ~$2,715M in FY2026E net sales across Construction & Material Handling, Agriculture, Industrial, Mining, and recurring Off-Highway Service Parts. While 9M 2026 GAAP segment operating profit ($58M, 2.9% margin) was heavily obscured by $64M of inventory step-up, $41M of PP&E step-up depreciation, and $64M of intangible amortization, underlying Adjusted EBITDA reached $285M (14.0% margin). Capturing management's $120M run-rate procurement and European footprint synergy program drives consolidated GAAP EBIT margins from 17.8% (FY2026E) to 22.3% (FY2031E) [ASSUMPTION].",
        "**Pillar 3 — Rapid Post-Acquisition Deleveraging & FCF Compounding:** Allison generated $811M of operating cash flow in 9M 2026 and already repaid >$410M of debt—fully extinguishing its $300M acquisition revolver draw and reducing first-lien net leverage to just 0.84x vs. the 5.50x covenant ceiling. With Base Case Levered FCF expanding from $849M (FY2026E) to $1,262M (FY2031E), Net Debt drops from $3,540M (Q3 2026) to $1,701M by FY2029E (0.9x GAAP EBITDA) while funding $300M/year in share repurchases and steady dividend growth [ASSUMPTION].",
        "**Pillar 4 — Multi-Year U.S. & NATO Tracked Defense Supercycle:** Defense net sales climbed +44.3% YoY in 9M 2026 to $280M (annualizing ~$370M in FY2026E vs. $146M in FY2022A). Recent awards—including Allison's largest defense contract in history (>$250M from BAE Systems Hägglunds for European tracked vehicles) and the November 12, 2026 $67M U.S. Army Abrams propulsion contract—provide high-margin multi-year revenue visibility through FY2031E ($494M Base Case) [ASSUMPTION].",
        "**Pillar 5 — Pragmatic Electrification Runway & Valuation Re-Rating Optionality:** Slower-than-projected Class 6–8 vocational BEV adoption extends the longevity of Allison's core ICE/hybrid automatic franchise well into the 2030s, while disciplined R&D (~3.6% of sales) maintains `eGen Power` e-Axle and `eGen Flex` hybrid readiness. At 8.9x FY2027E GAAP EBITDA (vs. 14.5x 10-peer median), even modest multiple normalization toward 10.0x–11.0x as one-time purchase-accounting costs roll off in FY2027E drives substantial equity appreciation.",
    ]
    for pt in pillars:
        add_bullet_para(doc, pt, symbol="■ ", font_size=9.2)

    add_chart(doc, "chart_05_segment_profitability_comparison.png",
              "Figure 5 - 9M 2026 Segment Net Sales vs. Adjusted EBITDA Margin",
              "ALSN Q3 2026 Form 10-Q Note T & Q3 2026 Earnings Release (filed Nov 2, 2026).", width_inches=5.6)

    add_chart(doc, "chart_06_defense_revenue_trajectory.png",
              "Figure 6 - Defense End-Market Revenue Trajectory (FY2022A–FY2031E)",
              "ALSN FY2023–FY2025 10-K Note 3, Q3 2026 10-Q Note D, Nov 12 2026 Abrams PR, internal model [ASSUMPTION].", width_inches=5.6)

    add_heading_bar(doc, "Key Investment Risks & Disconfirming Evidence", level=2)
    add_body_para(
        doc,
        "Maintaining strict analytical objectivity, we highlight balanced bear-case counterarguments: (1) Dana Off-Highway operates at structurally lower ~13–14% Adjusted EBITDA margins in more fragmented, price-sensitive OEM end markets than legacy Allison Transmission (37.5%), permanently diluting consolidated margin percentages and raising working-capital intensity; (2) record Q3 2026 NA On-Highway demand ($462M) partially benefits from EPA 2027 NOx pre-buying, creating 2027 digestion risk; (3) UAW Local 933's collective bargaining agreement expires in November 2027; and (4) secular commercial electrification could erode multi-speed transmission content and high-margin aftermarket parts demand over a 10–15 year horizon."
    )

    risk_matrix = [
        ["Dana Off-Highway Integration & Synergy Risk", "Company", "High / Medium", "Retained BU Pres. Craig Price & CFO Scott Mell; 2 FY26 guidance raises"],
        ["OEM Customer Concentration (Top 3 = 39% Legacy)", "Company", "Med-High / Low-Med", "Dana dilutes top-3 concentration ~45%; end-user fleet pull-through"],
        ["Unionized Labor (UAW Local 933 Exp. Nov 2027)", "Company", "Medium / Medium", "Constructive 2024 renewal track record; 30 global plants"],
        ["GM Perpetual Patent License Dependency", "Company", "Low-Med / Low", "Two decades of proprietary ECM calibrations & aftermarket moat"],
        ["Secular Commercial BEV Transition", "Industry", "High / Med (10Y+)", "Slow vocational BEV adoption; eGen Power/Flex & Defense/Off-Hwy mix"],
        ["Captive OEM AMT Competition (DT12 / I-Shift)", "Industry", "Medium / Med-High", "Torque-converter durability edge in severe stop-and-go duty cycles"],
        ["EPA 2027 Pre-Buy / Post-Buy Cyclicality", "Industry", "Medium / Med-High", "Municipal budgets (refuse/school/fire) + Defense/Ag recovery offsets"],
        ["Post-Deal Gross Debt ($4,037M) & SOFR Exposure", "Financial", "Medium / Low-Med", ">$410M repaid in 9M 26; 0.84x 1L net leverage; $996M revolver"],
        ["Goodwill & Intangibles ($4,410M = 50% Assets)", "Financial", "Low-Med / Low", "Disciplined ~6.8x EBITDA acquisition entry price"],
        ["Synchronized Ag / Industrial / Constr. Downturn", "Macro", "High / Medium", "Diversified across 9 end markets; Ag/Ind already near 2026 trough"],
        ["Tariffs, Trade Protectionism & EU Footprint", "Macro", "Medium / Med-High", "Localized 'in-region, for-region' 30-plant global footprint"],
        ["Aluminum & Steel Raw Material Inflation", "Macro", "Medium / Medium", "Index-based commodity cost-sharing inside OEM LTAs; $120M buying scale"],
    ]
    add_styled_table(
        doc,
        ["Risk Factor", "Category", "Severity / Likelihood", "Key Mitigants"],
        risk_matrix,
        col_widths=[2.25, 0.85, 1.25, 2.85],
        font_size=7.8,
        source_note="ALSN FY2025 Form 10-K Item 1A, Q3 2026 Form 10-Q, internal risk assessment."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Research Prose + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "2. COMPANY OVERVIEW (COMPANY 101)", level=1)
    md_secs = parse_md_sections(RESEARCH_MD)

    sec_chart_map = {
        "1. COMPANY OVERVIEW": ("chart_09_aftermarket_annuity_resilience.png", "Figure 9 - Recurring Aftermarket & Service Parts Revenue Annuity ($M)", "ALSN FY2023–FY2025 10-K, Q3 2026 10-Q Note D, internal model [ASSUMPTION]."),
        "4. PRODUCTS & SERVICES": ("chart_08_allison_transmission_mix.png", "Figure 8 - Allison Transmission FY2026E Revenue Mix ($3,315M Total)", "ALSN Q3 2026 10-Q Note D & internal FY2026E draft model [ASSUMPTION]."),
        "5. CUSTOMERS & GO-TO-MARKET STRATEGY": ("chart_07_offhighway_end_market_mix.png", "Figure 7 - Allison Off-Highway FY2026E Revenue Mix ($2,715M Total)", "ALSN Q3 2026 10-Q Note D & internal FY2026E draft model [ASSUMPTION]."),
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)": ("chart_15_tam_sam_som_breakdown.png", "Figure 15 - Global Propulsion & Off-Highway Addressable Market ($B) [ASSUMPTION]", "Top-down analyst estimates synthesized from SEC filings & OEM disclosures [ASSUMPTION]."),
    }
    ordered_t1_keys = [
        "1. COMPANY OVERVIEW",
        "2. COMPANY HISTORY",
        "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE",
        "4. PRODUCTS & SERVICES",
        "5. CUSTOMERS & GO-TO-MARKET STRATEGY",
        "6. INDUSTRY OVERVIEW",
        "7. COMPETITIVE LANDSCAPE",
        "8. MARKET OPPORTUNITY (TAM / SAM / SOM)",
        "9. RISK ASSESSMENT",
    ]
    for key in ordered_t1_keys:
        if key in md_secs:
            clean_title = re.sub(r"^\d+\.\s*", "", key).title().replace("Gtm", "GTM").replace("(Tam / Sam / Som)", "(TAM / SAM / SOM)")
            add_heading_bar(doc, clean_title, level=2)
            render_md_lines(doc, md_secs[key])
            if key in sec_chart_map:
                cf, cc, cs = sec_chart_map[key]
                add_chart(doc, cf, cc, cs, width_inches=5.6)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS", level=1)

    add_heading_bar(doc, "Historical Performance (FY2022A–FY2025A & LTM Q3 2026A)", level=2)
    add_body_para(
        doc,
        "Standalone Allison Transmission demonstrated remarkable through-cycle financial quality between FY2022A and FY2025A: net sales expanded from $2,769M (FY2022A) to a standalone peak of $3,225M (FY2024A) before moderating -6.7% to $3,010M in FY2025A amid softer Class 8 build rates—yet management still expanded FY2025A GAAP gross margin by +120 bps to **48.6%** and Non-GAAP Adjusted EBITDA margin by +140 bps to **37.5%** ($1,130M) through disciplined LTA pricing realization and aftermarket mix (FY2025 Form 10-K, Item 8). Free cash flow exceeded $655M in each of FY2023A–FY2025A ($659M, $658M, $661M), funding $845M of cumulative share repurchases and $261M of dividends over those three years."
    )
    add_body_para(
        doc,
        "Effective January 1, 2026, the Dana Off-Highway acquisition drove an immediate step-change in consolidated scale: LTM Q3 2026A net sales jumped +74.2% vs. FY2025A to **$5,243M** ($4,506M in 9M 2026 alone, +98.2% YoY), GAAP EBITDA rose to **$1,236M** (23.6% margin), Non-GAAP Adjusted EBITDA reached **$1,431M** (27.3% margin), and LTM Levered Free Cash Flow surged to **$831M** ($1,054M CFO less $223M CapEx) (Q3 2026 Form 10-Q). Importantly, Q3 2026 consolidated GAAP operating margin already rebounded sequentially to 19.8% ($304M EBIT on $1,534M sales) as initial inventory step-up amortization wound down ($1M in Q3 vs. $63M in H1 2026)."
    )

    add_chart(doc, "chart_02_consolidated_revenue_growth.png",
              "Figure 2 - Consolidated Net Sales ($M) & YoY Revenue Growth Trajectory",
              "ALSN FY2025 10-K, Q3 2026 10-Q, Nov 2 2026 Guidance, internal draft model [ASSUMPTION].", width_inches=5.7)

    # Full Revenue Model Table (FY23A, FY24A, FY25A, LTM Q3 26A, FY26E, FY27E, FY29E, FY31E)
    tbl_cols = [3, 4, 5, 6, 7, 8, 10, 12]
    rev_hdr = ["Segment / End Market ($M)"] + [ws_rev.cell(4, c).value.replace("LTM Q3 2026A", "LTM Q3 26") for c in tbl_cols]
    rev_rows = [
        ["North America On-Highway"] + [fmt_m(ws_rev.cell(6, c).value) for c in tbl_cols],
        ["Outside North America On-Highway"] + [fmt_m(ws_rev.cell(7, c).value) for c in tbl_cols],
        ["Global Off-Highway (Legacy)"] + [fmt_m(ws_rev.cell(8, c).value) for c in tbl_cols],
        ["Defense"] + [fmt_m(ws_rev.cell(9, c).value) for c in tbl_cols],
        ["Service Parts, Support Equip. & Other"] + [fmt_m(ws_rev.cell(10, c).value) for c in tbl_cols],
        ["**Total Allison Transmission**"] + [fmt_m(ws_rev.cell(11, c).value) for c in tbl_cols],
        ["Construction & Material Handling"] + [fmt_m(ws_rev.cell(15, c).value) for c in tbl_cols],
        ["Agriculture"] + [fmt_m(ws_rev.cell(16, c).value) for c in tbl_cols],
        ["Industrial"] + [fmt_m(ws_rev.cell(17, c).value) for c in tbl_cols],
        ["Mining"] + [fmt_m(ws_rev.cell(18, c).value) for c in tbl_cols],
        ["Service Parts, Specialty & Other (Off-Hwy)"] + [fmt_m(ws_rev.cell(19, c).value) for c in tbl_cols],
        ["**Total Allison Off-Highway**"] + [fmt_m(ws_rev.cell(20, c).value) for c in tbl_cols],
        ["**TOTAL CONSOLIDATED NET SALES**"] + [fmt_m(ws_rev.cell(23, c).value) for c in tbl_cols],
        ["United States (Geography)"] + [fmt_m(ws_rev.cell(29, c).value) for c in tbl_cols],
        ["Canada & Mexico"] + [fmt_m(ws_rev.cell(30, c).value) for c in tbl_cols],
        ["Europe, Middle East & Africa (EMEA)"] + [fmt_m(ws_rev.cell(31, c).value) for c in tbl_cols],
        ["Asia-Pacific & Rest of World"] + [fmt_m(ws_rev.cell(32, c).value) for c in tbl_cols],
    ]
    add_styled_table(
        doc, rev_hdr, rev_rows,
        col_widths=[2.16, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        highlight_rows={5, 11, 12},
        font_size=7.4,
        source_note="ALSN Financial Model Revenue Model tab; FY23–25A per 10-K Notes 3 & 22; LTM Q3 26 per 10-Q Note D; FY26E–31E [ASSUMPTION]."
    )

    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3 - Consolidated Revenue by Segment & End Market (Stacked Area, FY2022A–FY2031E)",
              "ALSN Financial Model Revenue Model tab [ASSUMPTION].", width_inches=5.7)

    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4 - Consolidated Revenue by Geography (Stacked Bar, FY2022A–FY2031E)",
              "ALSN FY2023–FY2025 10-K Note 22 (exact actuals); post-Dana FY26E–31E mix [ASSUMPTION].", width_inches=5.7)

    add_heading_bar(doc, "Projection Assumptions & Margin Bridge (FY2026E–FY2031E) [ASSUMPTION]", level=2)
    add_body_para(
        doc,
        "Our Base Case 5-year forward projections (`FY2027E–FY2031E`, anchored on our FY2026E guidance midpoint of **$6,030M** net sales and **$1,555M** Adjusted EBITDA) reflect deliberately disciplined industrial compounding (+3.8% FY2026E–FY2031E consolidated revenue CAGR to **$7,276M**):"
    )
    assump_bullets = [
        "**Segment Revenue Growth [ASSUMPTION]:** Allison Transmission compounds at +3.5% CAGR ($3,315M FY26E to $3,939M FY31E), incorporating conservative +1.5% NA On-Highway growth in FY2027E to absorb post-EPA-2027 pre-buy digestion before normalizing to +3.0%–3.5%, paired with +5.8% Defense CAGR ($370M to $494M) and +3.9% Service Parts CAGR. Allison Off-Highway compounds at +4.2% CAGR ($2,715M FY26E to $3,337M FY31E), led by cyclical recovery in Agriculture (+3.5%–5.5%) and Industrial (+3.0%–4.5%) off 2026 troughs plus secular Mining (+4.5%) and Construction (+4.3%) expansion.",
        "**Gross Margin & OpEx Synergy Expansion [ASSUMPTION]:** GAAP Gross Margin improves +155 bps in FY2027E (from 32.2% to 33.7%) as $65M of one-time inventory step-up rolls off and initial procurement synergies accrue, expanding further to 35.3% by FY2031E as Allison captures its $120M annual run-rate cost synergy target (procurement scale + European manufacturing footprint consolidation). SG&A leverages from 10.6% (FY26E, incl. $40M M&A fees) to 9.4% by FY31E, while Engineering R&D holds steady at 3.6% of sales ($224M–$262M/yr) to support `eGen` electrification, Defense `3040/4040 MX`, and Off-Highway motion controls.",
        "**GAAP vs. Non-GAAP Discipline & SBC Expensing:** Stock-Based Compensation ($35M FY26E rising to $45M FY31E) is strictly expensed inside GAAP EBIT, GAAP EBITDA, and DCF UFCF. GAAP EBIT margin expands +450 bps from 17.8% ($1,071M) in FY26E to 22.3% ($1,623M) in FY31E, while GAAP EBITDA rises from $1,401M (23.2%) to $1,968M (27.0%) and Non-GAAP Adjusted EBITDA reaches $2,013M (27.7%).",
        "**Capital Intensity, Working Capital & Capital Allocation [ASSUMPTION]:** Capital expenditures normalize from $250M in FY26E (4.1% of sales, incl. $20M integration CapEx) to 4.0% of sales ($249M–$291M/yr). Working capital efficiency improves gradually post-integration (DSO 52.0d to 48.5d; DIO 76.0d to 68.0d; DPO 70.0d to 67.0d). Annual Levered FCF compounds from $849M (FY26E) to $1,262M (FY31E), funding $350M/year in scheduled & discretionary debt paydown (retiring the $300M 2027 Senior Notes and slashing floating Term Loans), $300M/year in share repurchases (cutting diluted shares from 83.0M to 74.2M), and +$0.08/year dividend increases ($1.16 to $1.56/share).",
    ]
    for ab in assump_bullets:
        add_bullet_para(doc, ab)

    # Full Consolidated Income Statement Table
    is_hdr = ["Consolidated Income Statement ($M)"] + [ws_is.cell(4, c).value.replace("LTM Q3 2026A", "LTM Q3 26") for c in tbl_cols]
    is_rows = [
        ["**Net Sales**"] + [fmt_m(ws_is.cell(5, c).value) for c in tbl_cols],
        ["Cost of Sales"] + [fmt_m(ws_is.cell(7, c).value) for c in tbl_cols],
        ["**Gross Profit (GAAP)**"] + [fmt_m(ws_is.cell(8, c).value) for c in tbl_cols],
        ["Gross Margin (%)"] + [fmt_p(ws_is.cell(9, c).value) for c in tbl_cols],
        ["SG&A Expenses"] + [fmt_m(ws_is.cell(10, c).value) for c in tbl_cols],
        ["Engineering — R&D"] + [fmt_m(ws_is.cell(12, c).value) for c in tbl_cols],
        ["Impairment of Long-Lived Assets"] + [fmt_m(ws_is.cell(14, c).value) for c in tbl_cols],
        ["**Operating Income (GAAP EBIT)**"] + [fmt_m(ws_is.cell(16, c).value) for c in tbl_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_p(ws_is.cell(17, c).value) for c in tbl_cols],
        ["Interest Expense, Net"] + [fmt_m(ws_is.cell(18, c).value) for c in tbl_cols],
        ["Other Income (Expense), Net"] + [fmt_m(ws_is.cell(19, c).value) for c in tbl_cols],
        ["Income Before Taxes (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in tbl_cols],
        ["Income Tax Expense"] + [fmt_m(ws_is.cell(21, c).value) for c in tbl_cols],
        ["**Net Income (GAAP)**"] + [fmt_m(ws_is.cell(23, c).value) for c in tbl_cols],
        ["Diluted Shares Outstanding (M)"] + [f"{ws_is.cell(26, c).value:.1f}" for c in tbl_cols],
        ["**Diluted EPS (GAAP, $)**"] + [fmt_d(ws_is.cell(28, c).value) for c in tbl_cols],
        ["Total D&A (Depr. + Amort.)"] + [fmt_m(ws_is.cell(33, c).value) for c in tbl_cols],
        ["**GAAP EBITDA (SBC Expensed)**"] + [fmt_m(ws_is.cell(34, c).value) for c in tbl_cols],
        ["Stock-Based Compensation (Memo)"] + [fmt_m(ws_is.cell(36, c).value) for c in tbl_cols],
        ["**Adjusted EBITDA (Non-GAAP)**"] + [fmt_m(ws_is.cell(38, c).value) for c in tbl_cols],
        ["Adjusted EBITDA Margin (%)"] + [fmt_p(ws_is.cell(39, c).value) for c in tbl_cols],
    ]
    add_styled_table(
        doc, is_hdr, is_rows,
        col_widths=[2.16, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        highlight_rows={0, 2, 7, 13, 15, 17, 19},
        font_size=7.4,
        source_note="ALSN Financial Model Income Statement tab (SBC strictly expensed in GAAP EBIT & EBITDA; Non-GAAP reconciled separately)."
    )

    add_chart(doc, "chart_10_gross_margin_progression.png",
              "Figure 10 - GAAP Gross Profit ($M) & Margin Recovery Post-Dana Integration",
              "ALSN Financial Model Income Statement tab [ASSUMPTION].", width_inches=5.6)

    add_chart(doc, "chart_11_ebitda_ebit_margins.png",
              "Figure 11 - GAAP EBIT, GAAP EBITDA & Non-GAAP Adjusted EBITDA Margin Progression",
              "ALSN Financial Model Income Statement tab (GAAP vs. Non-GAAP explicitly separated) [ASSUMPTION].", width_inches=5.6)

    # Cash Flow & Balance Sheet Highlights Table
    cf_hdr = ["Cash Flow & Balance Sheet ($M)"] + [ws_bs.cell(4, c).value for c in tbl_cols]
    cf_rows = [
        ["**Operating Cash Flow (CFO)**"] + [fmt_m(ws_cf.cell(14, c).value) for c in tbl_cols],
        ["Capital Expenditures"] + [fmt_m(ws_cf.cell(15, c).value) for c in tbl_cols],
        ["Business Acquisitions (Dana Net Cash)"] + [fmt_m(ws_cf.cell(16, c).value) for c in tbl_cols],
        ["**Levered Free Cash Flow (FCF)**"] + [fmt_m(ws_cf.cell(31, c).value) for c in tbl_cols],
        ["FCF Margin (% of Net Sales)"] + [fmt_p(ws_cf.cell(32, c).value) for c in tbl_cols],
        ["Share Repurchases"] + [fmt_m(ws_cf.cell(21, c).value) for c in tbl_cols],
        ["Dividends Paid"] + [fmt_m(ws_cf.cell(22, c).value) for c in tbl_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in tbl_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(15, c).value) for c in tbl_cols],
        ["Total Gross Debt (Principal Face)"] + [fmt_m(ws_bs.cell(45, c).value) for c in tbl_cols],
        ["**Net Debt (Principal Face)**"] + [fmt_m(ws_bs.cell(46, c).value) for c in tbl_cols],
        ["Total Stockholders' Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in tbl_cols],
        ["**Net Debt / GAAP EBITDA (x)**"] + [fmt_x(ws_bs.cell(47, c).value) for c in tbl_cols],
        ["Balance Sheet Check (Assets - L - E)"] + [f"{ws_bs.cell(36, c).value:.2f}" for c in tbl_cols],
    ]
    add_styled_table(
        doc, cf_hdr, cf_rows,
        col_widths=[2.16, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63, 0.63],
        highlight_rows={0, 3, 10, 12},
        font_size=7.4,
        source_note="ALSN Financial Model Cash Flow Statement & Balance Sheet tabs (Balance Check = 0.00 across all 11 periods & all 3 scenarios)."
    )

    add_chart(doc, "chart_12_free_cash_flow_conversion.png",
              "Figure 12 - Operating Cash Flow, CapEx & Levered Free Cash Flow ($M)",
              "ALSN Financial Model Cash Flow Statement tab [ASSUMPTION].", width_inches=5.6)

    add_chart(doc, "chart_13_eps_and_share_count.png",
              "Figure 13 - GAAP Diluted EPS Compounding vs. Share Count Reduction",
              "ALSN Financial Model Income Statement tab [ASSUMPTION].", width_inches=5.6)

    add_chart(doc, "chart_16_working_capital_cycle.png",
              "Figure 16 - Working Capital Efficiency: DSO, DIO, DPO & Cash Conversion Cycle",
              "ALSN Financial Model Balance Sheet tab [ASSUMPTION].", width_inches=5.6)

    add_chart(doc, "chart_17_deleveraging_trajectory.png",
              "Figure 17 - Post-Dana Deleveraging Trajectory (Gross Debt, Cash, Net Debt / EBITDA)",
              "ALSN Financial Model Balance Sheet tab [ASSUMPTION].", width_inches=5.6)

    add_heading_bar(doc, "Scenario Analysis: Bear / Base / Bull Comparison", level=2)
    add_body_para(
        doc,
        "Our model features a single workbook-wide live scenario selector (`Scenarios!Case`: 1=Bear, 2=Base, 3=Bull) that dynamically drives segment growth rates, gross margin spread, SG&A leverage, CapEx, tax rates, buybacks, debt paydowns, terminal growth `g`, terminal exit EBITDA multiple, and applied comps multiples across all 9 tabs while maintaining `0.00` Balance Sheet checks in every case:"
    )
    sc_tbl = [
        ["Bear Case (Case 1)", "20%", "$6,009M", "$6,431M (+1.6%)", "$1,644M (25.6%)", "$11.71", "$1,040M", "1.50% / 8.0x / 9.0x", "$121.00 (-3.7%)"],
        ["**Base Case (Case 2)**", "**60%**", "**$6,235M**", "**$7,276M (+3.8%)**", "**$1,968M (27.0%)**", "**$16.09**", "**$1,262M**", "**2.00% / 9.0x / 10.0x**", "**$164.00 (+30.6%)**"],
        ["Bull Case (Case 3)", "20%", "$6,465M", "$8,213M (+6.1%)", "$2,300M (28.0%)", "$20.77", "$1,475M", "2.50% / 10.5x / 11.5x", "$216.00 (+72.0%)"],
        ["**Prob.-Weighted EV**", "**100%**", "—", "—", "—", "—", "—", "—", "**$165.96 (+32.1%)**"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "FY27E Rev", "FY31E Rev (CAGR)", "FY31E EBITDA (Mgn)", "FY31E EPS", "FY31E FCF", "g / Exit / Comps", "Implied Target"],
        sc_tbl,
        col_widths=[1.15, 0.45, 0.65, 0.98, 1.00, 0.58, 0.62, 0.95, 0.82],
        highlight_rows={1, 3},
        font_size=7.3,
        source_note="ALSN Financial Model Scenarios & Valuation Summary tabs (verified across Case 1/2/3 via LibreOffice) [ASSUMPTION]."
    )

    add_chart(doc, "chart_14_scenario_comparison_rev_ebitda.png",
              "Figure 14 - Bear / Base / Bull Revenue & GAAP EBITDA Trajectories (FY2026E–FY2031E)",
              "ALSN Financial Model Scenarios tab toggled across Case 1, Case 2, and Case 3 [ASSUMPTION].", width_inches=5.7)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "4. VALUATION ANALYSIS", level=1)

    add_body_para(
        doc,
        "We derive our **$164.00** 12-month Price Target (rounded from **$164.33** blended) using a balanced three-pillar institutional framework: **50% DCF Perpetuity Growth ($178.15)**, **25% DCF Exit EV/EBITDA Multiple ($155.18)**, and **25% Comparable Company Trading Multiples ($145.85)**. Because Allison is the acquirer rather than a takeover candidate, Precedent M&A Transactions carry 0% target weight."
    )

    add_heading_bar(doc, "Weighted Average Cost of Capital (Gross-Capitalization WACC = 8.43%)", level=2)
    wacc_rows = [
        ["Risk-Free Rate (10Y US Treasury, ^TNX)", f"{ws_wacc['B6'].value*100:.2f}%", "Yahoo Finance ^TNX close 4.936% as of 2026-11-27"],
        ["Raw 5Y Monthly Beta / Blume-Adjusted Beta", f"{ws_wacc['B7'].value:.3f} / {ws_wacc['B8'].value:.3f}", "59-month regression ALSN vs. ^GSPC; (2/3)*Raw + (1/3)*1.0"],
        ["Equity Risk Premium (ERP)", f"{ws_wacc['B9'].value*100:.2f}%", "Institutional US implied ERP benchmark [ASSUMPTION]"],
        ["**Cost of Equity (Ke)**", f"**{ws_wacc['B10'].value*100:.2f}%**", "Rf + Blume-Adjusted Beta × ERP"],
        ["Pre-Tax Cost of Debt (Kd) / Marginal Tax Rate", f"{ws_wacc['B13'].value*100:.2f}% / {ws_wacc['B14'].value*100:.1f}%", "Post-Dana 5.875% Notes 2033 & 5.54% TL 2033; 23.0% tax rate"],
        ["**After-Tax Cost of Debt**", f"**{ws_wacc['B15'].value*100:.2f}%**", "Kd × (1 - Tax Rate)"],
        ["Market Cap (E) / Gross Debt (D) / Preferred (P)", f"${ws_wacc['B19'].value:,.1f}M / ${ws_wacc['B20'].value:,.1f}M / $0.0M", "Gross Capitalization = $14,461.8M (72.09% E / 27.91% D / 0.00% P)"],
        ["**Weighted Average Cost of Capital (WACC)**", f"**{ws_wacc['B29'].value*100:.2f}%**", "Gross-Cap Weighted Average (WACC!B29 = DCF_WACC)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Calculation Basis"], wacc_rows,
        col_widths=[2.55, 1.45, 3.20], highlight_rows={3, 5, 7}, font_size=8.0,
        source_note="ALSN Financial Model WACC tab; Q3 2026 Form 10-Q Note I; Yahoo Finance as of 2026-11-27."
    )

    add_chart(doc, "chart_18_debt_maturity_profile.png",
              "Figure 18 - Post-Dana Debt Maturity Wall & Rate Mix (as of September 30, 2026)",
              "ALSN Q3 2026 Form 10-Q Note I (filed Nov 4, 2026); $996M Revolver undrawn.", width_inches=5.6)

    add_heading_bar(doc, "Discounted Cash Flow (DCF) Valuation — EOY Discounting (FY2027E–FY2031E)", level=2)
    add_body_para(
        doc,
        "Discounting five full forward years of Unlevered Free Cash Flow (`FY2027E–FY2031E`, with SBC strictly expensed inside GAAP EBIT) under End-of-Year (EOY) discounting at **8.43% WACC** yields **$4,604.4M** in PV of explicit UFCFs. Under **Perpetuity Growth (`g = 2.00%`, strictly below WACC and long-term nominal GDP)**, undiscounted Terminal Value equals **$20,564.1M** (implying a reasonable **10.5x** FY31E GAAP EBITDA) and PV of Terminal Value equals **$13,722.3M** (**74.9% of Implied EV**). Consistent with institutional valuation integrity, we retain our fundamental WACC (8.43%) and conservative `g` (2.00%) rather than tuning inputs to force TV/EV inside the 50%–70% mature-company diagnostic band, and cross-check directly against **Exit Multiple DCF (`9.0x` FY31E GAAP EBITDA = $155.18/sh, 72.0% TV/EV, implying 1.00% perpetuity g)** and Trading Comps ($145.85/sh)."
    )

    dcf_hdr = ["DCF Cash Flow & Bridge ($M, except $/sh)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total"]
    dcf_rows = [
        ["GAAP EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(27, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(27, c).value for c in range(3, 8)))],
        ["Less: Cash Taxes on EBIT (22.5%)"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(30, c).value for c in range(3, 8)))],
        ["**NOPAT (EBIAT)**"] + [fmt_m(ws_dcf.cell(31, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(31, c).value for c in range(3, 8)))],
        ["Plus: D&A"] + [fmt_m(ws_dcf.cell(32, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(32, c).value for c in range(3, 8)))],
        ["Less: Capital Expenditures"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(3, 8)] + [fmt_m(sum(ws_dcf.cell(34, c).value for c in range(3, 8)))],
        ["Less: Change in Net Working Capital"] + [f"{ws_dcf.cell(35, c).value:,.1f}" for c in range(3, 8)] + [f"{sum(ws_dcf.cell(35, c).value for c in range(3, 8)):,.1f}"],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [f"{ws_dcf.cell(36, c).value:,.1f}" for c in range(3, 8)] + [f"{ws_dcf['H36'].value:,.1f}"],
        ["EOY Discount Factor (8.43% WACC)"] + [f"{ws_dcf.cell(39, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["**Present Value of Explicit UFCF**"] + [f"{ws_dcf.cell(40, c).value:,.1f}" for c in range(3, 8)] + [f"{ws_dcf['H40'].value:,.1f}"],
    ]
    add_styled_table(
        doc, dcf_hdr, dcf_rows, col_widths=[2.40, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        highlight_rows={2, 6, 8}, font_size=7.7,
        source_note="ALSN Financial Model DCF tab (SBC strictly expensed; EOY discounting t = 1..5) [ASSUMPTION]."
    )

    bridge_tbl = [
        ["PV of Explicit 5-Year UFCFs ($M)", f"${ws_dcf['C44'].value:,.1f}", f"${ws_dcf['D44'].value:,.1f}"],
        ["Terminal Assumption", "g = 2.00% (Implies 10.5x FY31E EBITDA)", "9.0x FY31E EBITDA (Implies 1.00% g)"],
        ["Undiscounted Terminal Value ($M)", f"${ws_dcf['C47'].value:,.1f}", f"${ws_dcf['D47'].value:,.1f}"],
        ["PV of Terminal Value (EOY, t = 5.0) ($M)", f"${ws_dcf['C49'].value:,.1f} ({ws_dcf['C51'].value*100:.1f}% EV)", f"${ws_dcf['D49'].value:,.1f} ({ws_dcf['D51'].value*100:.1f}% EV)"],
        ["**Implied Enterprise Value ($M)**", f"**${ws_dcf['C50'].value:,.1f}**", f"**${ws_dcf['D50'].value:,.1f}**"],
        ["Less: Net Debt ($4,037.0M Debt - $497.0M Cash)", "($3,540.0)", "($3,540.0)"],
        ["**Implied Equity Value ($M)**", f"**${ws_dcf['C54'].value:,.1f}**", f"**${ws_dcf['D54'].value:,.1f}**"],
        ["**Implied Share Price (÷ 83.00M Shares)**", f"**${ws_dcf['C56'].value:.2f} ({ws_dcf['C57'].value*100:+.1f}%)**", f"**${ws_dcf['D56'].value:.2f} ({ws_dcf['D57'].value*100:+.1f}%)**"],
    ]
    add_styled_table(
        doc, ["Enterprise-to-Equity Valuation Bridge", "Perpetuity Growth (50% Wt)", "Exit Multiple (25% Wt)"],
        bridge_tbl, col_widths=[2.80, 2.20, 2.20], highlight_rows={4, 6, 7}, font_size=8.0,
        source_note="ALSN Financial Model DCF tab; Q3 2026 Form 10-Q Balance Sheet & Note I."
    )

    add_chart(doc, "chart_29_dcf_ev_to_equity_bridge.png",
              "Figure 29 - Base Case DCF Enterprise-to-Equity Value Bridge Waterfall ($M)",
              "ALSN Financial Model DCF tab (8.43% WACC, 2.00% g, EOY discounting).", width_inches=5.6)

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 28 - 5×5 DCF Sensitivity Heatmap: WACC vs. Terminal Growth Rate ($/share)",
              "ALSN Financial Model DCF tab live SUMPRODUCT Sensitivity Table A (Center = $178.15).", width_inches=5.4)

    add_heading_bar(doc, "Comparable Company Analysis (10 Industrial & Drivetrain Peers)", level=2)
    add_body_para(
        doc,
        "We compare ALSN against 10 public commercial vehicle drivetrain, vocational/defense, and industrial motion/propulsion peers (`CMI`, `PCAR`, `DAN`, `BWA`, `OSK`, `TKR`, `ETN`, `PH`, `WAB`, `RBC`). While ALSN's FY2027E GAAP EBITDA margin (**25.1%**) ranks in the **top quartile** of the peer group (exceeding the 10-peer median of **16.4%** by +870 bps), ALSN trades at just **8.9x FY2027E GAAP EBITDA**—a 5.6x turn discount to the 10-peer median (**14.5x**). Conservatively applying **10.0x FY2027E GAAP EBITDA** (aligned with the Core 6 commercial drivetrain median of **9.9x** and ~31% below the 10-peer median to price in ICE transition and Dana integration risk) yields **$145.85/share** (Low $127.00 at 9.0x / High $174.12 at 11.5x)."
    )

    comp_hdr = ["Company", "Ticker", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "GM %", "EBITDA %", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in range(6, 16):
        comp_rows.append([
            ws_comps.cell(r, 1).value, ws_comps.cell(r, 2).value,
            fmt_d(ws_comps.cell(r, 4).value), fmt_m(ws_comps.cell(r, 5).value),
            fmt_m(ws_comps.cell(r, 8).value), fmt_m(ws_comps.cell(r, 9).value),
            fmt_p(ws_comps.cell(r, 10).value), fmt_p(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value), fmt_x(ws_comps.cell(r, 14).value),
        ])
    for r, lbl in [(17, "Maximum"), (18, "75th Percentile"), (19, "**Median (All 10 Peers)**"), (20, "25th Percentile"), (21, "Minimum"), (22, "**Core 6 Drivetrain Median**")]:
        comp_rows.append([
            lbl, "—", "—", "—", "—", "—",
            fmt_p(ws_comps.cell(r, 10).value), fmt_p(ws_comps.cell(r, 12).value),
            fmt_x(ws_comps.cell(r, 13).value), fmt_x(ws_comps.cell(r, 14).value),
        ])
    comp_rows.append([
        "**Allison Transmission (FY27E)**", "**ALSN**", fmt_d(ws_comps["D25"].value), fmt_m(ws_comps["E25"].value),
        fmt_m(ws_comps["H25"].value), fmt_m(ws_comps["I26"].value), fmt_p(ws_comps["J26"].value),
        fmt_p(ws_comps["L26"].value), fmt_x(ws_comps["M26"].value), fmt_x(ws_comps["N26"].value),
    ])
    add_styled_table(
        doc, comp_hdr, comp_rows,
        col_widths=[1.70, 0.50, 0.62, 0.65, 0.68, 0.65, 0.58, 0.62, 0.62, 0.58],
        highlight_rows={12, 15, 16}, font_size=7.2,
        source_note="Yahoo Finance peer LTM financials & prices (2026-11-30); ALSN FY2027E internal model at $125.60 close (2026-11-27)."
    )

    add_chart(doc, "chart_30_comps_margin_vs_multiple.png",
              "Figure 30 - Peer Profitability vs. Valuation: EBITDA Margin vs. EV/EBITDA Scatter",
              "ALSN Financial Model Comparable Companies tab; Yahoo Finance (2026-11-30).", width_inches=5.6)

    add_chart(doc, "chart_31_peer_multiples_comparison.png",
              "Figure 31 - Peer Trading Multiples Comparison: EV/EBITDA & Forward P/E",
              "ALSN Financial Model Comparable Companies tab; Yahoo Finance (2026-11-30).", width_inches=5.7)

    add_heading_bar(doc, "Blended Valuation Summary, Football Field & Catalysts", level=2)
    val_hdr = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied FY27E EV/EBITDA"]
    val_rows = []
    for r in (6, 7, 8, 9, 10):
        val_rows.append([
            ("**" + ws_val.cell(r, 1).value + "**") if r == 10 else ws_val.cell(r, 1).value,
            fmt_d(ws_val.cell(r, 2).value), fmt_d(ws_val.cell(r, 3).value), fmt_d(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value), fmt_d(ws_val.cell(r, 6).value),
            fmt_x(ws_val.cell(r, 7).value) if ws_val.cell(r, 7).value else "—",
        ])
    val_rows.append(["**12-Month Price Target (Rounded) / Rating**", "—", f"**${ws_val['C14'].value:.2f}**", "—", "**Buy**", f"**{ws_val['C15'].value*100:+.1f}%**", fmt_x(ws_val["C21"].value)])
    add_styled_table(
        doc, val_hdr, val_rows, col_widths=[2.45, 0.72, 0.78, 0.72, 0.60, 0.88, 1.05],
        highlight_rows={4, 5}, font_size=7.8,
        source_note="ALSN Financial Model Valuation Summary tab; Current Price = $125.60 (2026-11-27 close)."
    )

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 32 - Valuation Football Field & Implied Share Price Range ($/share)",
              "ALSN Financial Model Valuation Summary tab; Yahoo Finance market close 2026-11-27.", width_inches=5.7)

    add_body_para(
        doc,
        "**Key 12–18 Month Catalysts:** (1) **February 2027 Q4 2026 Earnings & Initial FY2027 Guidance**—delivering on twice-raised FY2026 guidance ($6,025M sales / $1,555M Adj. EBITDA midpoint) and detailing 2027 synergy capture; (2) **H1–H2 2027 Accelerated Deleveraging & October 2027 $300M Senior Notes Retirement**—cutting Net Debt/EBITDA below 2.0x out of organic FCF and stepping up repurchases under the $1,068M remaining authorization; (3) **H2 2027 Off-Highway Agriculture & Industrial Cyclical Inflection** off 2026 troughs; and (4) **2027 Defense Delivery Ramp** on the >$250M BAE Hägglunds and $67M Abrams contracts."
    )

    # =========================================================================
    # APPENDICES A, B, C (MANDATORY)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "APPENDIX A: EXTENDED MODEL SCHEDULES (DANA PPA & DEBT STACK)", level=1)

    ppa_rows = [
        ["Cash & Cash Equivalents Acquired", "$101.0M", "Accounts Payable Assumed (net $2M settl.)", "$413.0M"],
        ["Accounts Receivable Acquired", "$362.0M", "Product Warranty & Deferred Rev. (CL)", "$69.0M"],
        ["Inventories Acquired (incl. Step-Up)", "$578.0M", "Current Debt & Other Current Liabilities", "$197.0M"],
        ["Other Current Assets Acquired", "$115.0M", "Deferred Income Taxes Assumed", "$301.0M"],
        ["Property, Plant & Equipment (Fair Value)", "$865.0M", "Finance Lease Liabilities Assumed", "$35.0M"],
        ["Identifiable Intangible Assets (19y Cust / 8y Trade)", "$875.0M", "Other Non-Current Liabilities Assumed", "$153.0M"],
        ["Goodwill Recognized", "$770.0M", "**Total Liabilities Assumed**", "**$1,168.0M**"],
        ["Other Non-Current Assets Acquired", "$132.0M", "**Final Purchase Price (Net Cash $2,529M)**", "**$2,628.0M**"],
    ]
    add_styled_table(
        doc, ["Assets Acquired (Jan 1, 2026 PPA)", "Fair Value", "Liabilities Assumed & Consideration", "Fair Value"],
        ppa_rows, col_widths=[2.45, 1.15, 2.45, 1.15], highlight_rows={6, 7}, font_size=7.8,
        source_note="ALSN Q3 2026 Form 10-Q Note B (filed Nov 4, 2026), reflecting $34M closing working-capital/debt true-up."
    )

    debt_rows = []
    for tr in range(33, 40):
        debt_rows.append([
            ws_wacc.cell(tr, 1).value,
            f"${ws_wacc.cell(tr, 2).value:,.1f}M",
            f"{ws_wacc.cell(tr, 3).value*100:.3f}%",
            ws_wacc.cell(tr, 4).value,
            f"${ws_wacc.cell(tr, 5).value:,.1f}M",
        ])
    debt_rows.append([
        "**Total Gross Debt (Face) & Weighted-Avg Coupon**",
        f"**${ws_wacc['B40'].value:,.1f}M**",
        f"**{ws_wacc['C40'].value*100:.2f}%**",
        "—",
        f"**${ws_wacc['E40'].value:,.1f}M**",
    ])
    add_styled_table(
        doc, ["Debt Instrument (as of Sep 30, 2026)", "Principal ($M)", "Coupon / Rate", "Maturity", "Est. Annual Interest"],
        debt_rows, col_widths=[2.65, 1.15, 1.10, 1.05, 1.25], highlight_rows={7}, font_size=7.8,
        source_note="ALSN Q3 2026 Form 10-Q Note I (filed Nov 4, 2026); BS carrying value $4,012M net of $25M deferred financing costs; $996M revolver undrawn."
    )

    add_heading_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    src_links = [
        ("SEC Form 10-Q (Q3 2026, period ended September 30, 2026 — filed November 4, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526446328/alsn-20260930.htm"),
        ("SEC Form 8-K (Off-Highway Analyst Teach-In Day Presentation — filed November 10, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526454553/d185962d8k.htm"),
        ("SEC Form 8-K Exhibit 99.1 (Q3 2026 Earnings Release & Updated FY2026 Guidance — filed November 2, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526443664/d187329dex991.htm"),
        ("SEC Form DEF 14A (2026 Definitive Proxy Statement — filed March 25, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000114036126011093/ny20058865x1_def14a.htm"),
        ("SEC Form 8-K/A Exhibit 99.3 (Dana Off-Highway Unaudited Pro Forma Combined Financials — filed March 16, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526106549/d114759dex993.htm"),
        ("SEC Form 10-K (FY2025 Annual Report — filed February 24, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526065627/alsn-20251231.htm"),
        ("SEC Form 8-K (Completion of Dana Off-Highway Acquisition & Amendment No. 5 — filed January 2, 2026)",
         "https://www.sec.gov/Archives/edgar/data/1411207/000119312526000343/d97247d8k.htm"),
        ("Allison Transmission Investor Relations & Press Releases ($67M Abrams Contract Nov 12, 2026; Dividend Nov 11, 2026; Leadership Bios)",
         "https://ir.allisontransmission.com/"),
        ("Yahoo Finance Market Data (ALSN close $125.60, 52W range $86.98–$137.62, ^TNX 4.94%, 10-peer multiples as of Nov 27–30, 2026)",
         "https://finance.yahoo.com/quote/ALSN"),
    ]
    for label, url in src_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.14)
        p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• ")
        r.font.name = "Calibri"
        r.font.size = Pt(8.8)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url, font_size=8.8)

    add_heading_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with automated modeling assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It may not be distributed externally, published, or relied upon for trading decisions.",
        "**Not Investment Advice:** This research draft is provided solely for informational and internal review purposes and does not constitute personalized investment advice, a fiduciary recommendation, a solicitation, or an offer to buy or sell any security or financial instrument. Past performance is not indicative of future results.",
        "**Data Sources, GAAP/Non-GAAP Separation & Assumptions:** Historical financial figures are extracted directly from audited SEC EDGAR filings (Form 10-K, Form 10-Q, Form 8-K, Form DEF 14A) and verified via automated reconciliation against SEC XBRL ground truth. GAAP and Non-GAAP metrics are explicitly separated and reconciled throughout; Stock-Based Compensation is strictly expensed inside GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow. All forward projections, synergy realizations, TAM estimates, and valuation multiples represent illustrative internal analyst assumptions (`[ASSUMPTION]`) subject to revision. Any unverified items are explicitly marked `[UNSOURCED]`.",
        "**Valuation & Risk Notice:** Equity investments in cyclical industrial and commercial-vehicle suppliers involve substantial risk of capital loss, including macroeconomic downturns, M&A integration risk, customer concentration, labor negotiations, leverage, and technological disruption. Target prices represent 12-month illustrative estimates under stated assumptions and are not guaranteed outcomes.",
    ]
    for dtxt in disc_items:
        add_body_para(doc, dtxt, space_after=4.0, font_size=8.5)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for ci, h in enumerate(["Prepared for Review By", "Supervisory Sign-Off", "Report Date & Status"]):
        c = sign_tbl.rows[0].cells[ci]
        set_cell_shading(c, SUBHDR_HEX)
        set_cell_margins(c, top=40, bottom=40, left=60, right=60)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    for ci, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 | DRAFT — INTERNAL ONLY"]):
        c = sign_tbl.rows[1].cells[ci]
        set_cell_margins(c, top=50, bottom=50, left=60, right=60)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(v)
        r.font.name = "Calibri"
        r.font.size = Pt(8.5)
        r.bold = True
        r.font.color.rgb = DARK_RGB
    for r in sign_tbl.rows:
        for ci in range(3):
            r.cells[ci].width = Inches(2.4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX initiation report to {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")
    return OUT_DOCX


if __name__ == "__main__":
    build_docx()
