#!/usr/bin/env python3
"""
Programmatically assemble institutional Initiating Coverage Draft DOCX for Dassault Aviation S.A. (AM.PA)
Integrates:
  - Task 1 prose (AM.PA_Research_Document_2026-11-30.md) converted cleanly to native Word styles (zero raw markdown tokens)
  - Task 2 & Task 3 audited Excel tables (AM.PA_Financial_Model_2026-11-30.xlsx, data_only=True)
  - Task 3 valuation narrative (AM.PA_Valuation_Analysis_2026-11-30.md)
  - Task 4 20 300-DPI PNG charts (research/companies/AM.PA/reports/charts/)
  - Mandatory Appendices (Extended Model Tables, Clickable Hyperlink Sources, Disclosures & Disclaimers)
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

ROOT = Path("research/companies/AM.PA")
MODEL_PATH = ROOT / "models/AM.PA_Financial_Model_2026-11-30.xlsx"
RES_MD = ROOT / "reports/AM.PA_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports/AM.PA_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/AM.PA_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F5F7FA"
TOTAL_HEX = "BDD7EE"
RED_HEX = "B71C1C"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB7, 0x1C, 0x1C)
GREEN_RGB = RGBColor(0x1B, 0x5E, 0x20)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=50, bottom=50, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK,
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
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18"); rPr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1"); rPr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single"); rPr.append(u)
    new_run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_formatted_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB):
    """Parse **bold**, *italic*, and code inline markdown into native Word runs (zero raw tokens!)."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, text: str, level: int = 1, page_break_before: bool = False):
    h = doc.add_heading(level=level)
    h.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    h.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    h.paragraph_format.keep_with_next = True
    if page_break_before:
        h.paragraph_format.page_break_before = True
    r = h.add_run(text)
    r.font.name = "Calibri"
    r.font.bold = True
    if level == 1:
        r.font.size = Pt(14)
        r.font.color.rgb = NAVY_RGB
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        r.font.size = Pt(11.5)
        r.font.color.rgb = NAVY_RGB
    else:
        r.font.size = Pt(10.5)
        r.font.color.rgb = DARK_RGB
    return h


def add_body_p(doc, text: str, space_after: float = 4.5, font_size: float = 9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_bullet_p(doc, text: str, symbol: str = "• ", font_size: float = 9.3, space_after: float = 3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(font_size)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)
    return p


def add_chart(doc, filename: str, caption: str, source: str, width_in: float = 5.95):
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"; rc.font.size = Pt(9.5); rc.font.bold = True; rc.font.color.rgb = NAVY_RGB

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    p_src = doc.add_paragraph()
    p_src.paragraph_format.space_before = Pt(0)
    p_src.paragraph_format.space_after = Pt(6)
    rs = p_src.add_run(f"Source: {source}")
    rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.italic = True; rs.font.color.rgb = SLATE_RGB


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    total_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
    pad_v: int = 35,
    col_widths: list[float] | None = None,
):
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        r = pc.add_run(caption)
        r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.bold = True; r.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = col_widths is None
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, htxt in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        if col_widths is not None:
            cell.width = Inches(col_widths[j])
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        clean_h = str(htxt).replace("**", "").replace("*", "").replace("`", "")
        r = p.add_run(clean_h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = WHITE_RGB

    for i, rvals in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_tot = i in total_rows
        is_bld = i in bold_rows or is_tot
        bg = TOTAL_HEX if is_tot else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rvals):
            cell = row_obj.cells[j]
            if bg != "FFFFFF":
                shade_cell(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if col_widths is not None:
                cell.width = Inches(col_widths[j])
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bld
            r.font.color.rgb = NAVY_RGB if is_tot else DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(f"Source: {source}")
        rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.italic = True; rs.font.color.rgb = SLATE_RGB
    return tbl


def parse_md_sections(md_text: str) -> dict[str, str]:
    """Split a markdown document by '## ' level-2 headings."""
    sections = {}
    parts = re.split(r"\n(?=## )", md_text)
    for p in parts:
        lines = p.strip().splitlines()
        if not lines:
            continue
        if lines[0].startswith("## "):
            title = lines[0][3:].strip()
            sections[title] = "\n".join(lines[1:]).strip()
    return sections


def render_md_block(doc, md_body: str):
    """Convert markdown paragraphs, ###/#### headings, bullet lists, and pipe tables into native Word elements."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        # Pipe table
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                trows.append([c.strip() for c in lines[i].strip("|").split("|")])
                i += 1
            tot_r = {idx for idx, rv in enumerate(trows) if any(k in rv[0].lower() for k in ("total", "median", "blended", "expected value"))}
            add_styled_table(doc, hdrs, trows, total_rows=tot_r, font_size=7.8)
            continue
        if line.startswith("#### "):
            add_section_heading(doc, line[5:].strip(), level=3)
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if re.match(r"^[-•]\s+", line):
            add_bullet_p(doc, re.sub(r"^[-•]\s+", "", line))
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.)\s+(.*)", line)
            add_bullet_p(doc, m.group(2), symbol=f"{m.group(1)} ")
            i += 1
            continue
        # Paragraph
        buf = [line]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if not nxt or nxt.startswith(("#", "|", "- ", "• ", "---")) or re.match(r"^\d+\.\s+", nxt):
                break
            buf.append(nxt)
            i += 1
        add_body_p(doc, " ".join(buf))


def fmt_num(v, dec=1):
    if v is None:
        return "—"
    if v < 0:
        return f"({abs(v):,.{dec}f})"
    return f"{v:,.{dec}f}"


def fmt_pct(v, dec=1):
    if v is None:
        return "—"
    return f"{v*100:.{dec}f}%"


def main():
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
    val_sections = parse_md_sections(VAL_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Configure compact institutional margins (0.65" L/R -> 7.2" usable width; 0.6" T/B)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.different_first_page_header_footer = False

        # Footer on every page
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Dassault Aviation S.A. (AM.PA)   |   Page ")
        r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = SLATE_RGB
        rp = fp.add_run(); rp.font.name = "Calibri"; rp.font.size = Pt(7.5); rp.font.color.rgb = SLATE_RGB
        add_field(rp, "PAGE")
        r2 = fp.add_run(" of "); r2.font.name = "Calibri"; r2.font.size = Pt(7.5); r2.font.color.rgb = SLATE_RGB
        rn = fp.add_run(); rn.font.name = "Calibri"; rn.font.size = Pt(7.5); rn.font.color.rgb = SLATE_RGB
        add_field(rn, "NUMPAGES")

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Prominent Draft Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0); p_draft.paragraph_format.space_after = Pt(3)
    rd = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd.font.name = "Calibri"; rd.font.size = Pt(8.5); rd.font.bold = True; rd.font.color.rgb = RED_RGB

    # Navy Header Bar
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = hdr_tbl.rows[0].cells
    shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
    set_cell_margins(c0, 60, 60, 90, 60); set_cell_margins(c1, 60, 60, 60, 90)
    c0.width = Inches(4.8); c1.width = Inches(2.4)
    p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(0)
    r0a = p0.add_run("INITIATING COVERAGE  |  DASSAULT AVIATION S.A.\n")
    r0a.font.name = "Calibri"; r0a.font.size = Pt(13); r0a.font.bold = True; r0a.font.color.rgb = WHITE_RGB
    r0b = p0.add_run("Euronext Paris: AM.PA  |  ISIN: FR0014004L86  |  European Aerospace & Defense")
    r0b.font.name = "Calibri"; r0b.font.size = Pt(8.5); r0b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("November 30, 2026\n")
    r1a.font.name = "Calibri"; r1a.font.size = Pt(10); r1a.font.bold = True; r1a.font.color.rgb = WHITE_RGB
    r1b = p1.add_run("Market Close: Nov. 27, 2026 | EUR")
    r1b.font.name = "Calibri"; r1b.font.size = Pt(8.0); r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top Split: Left Rating Box + Analyst Block | Right Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    lc, rc = top_tbl.rows[0].cells
    lc.width = Inches(3.05); rc.width = Inches(4.15)
    shade_cell(lc, ZEBRA_HEX)
    set_cell_margins(lc, 55, 55, 80, 70); set_cell_margins(rc, 30, 30, 40, 20)

    lp = lc.paragraphs[0]; lp.paragraph_format.space_after = Pt(3); lp.paragraph_format.line_spacing = 1.08
    r_rat = lp.add_run("RATING: BUY\n")
    r_rat.font.name = "Calibri"; r_rat.font.size = Pt(13); r_rat.font.bold = True; r_rat.font.color.rgb = GREEN_RGB

    curr_px = float(ws_dcf["C7"].value)
    pt_px = float(ws_val["E20"].value)
    upside = float(ws_val["G20"].value) * 100
    tot_ret = float(ws_val["C10"].value) * 100
    mcap = float(ws_dcf["C9"].value)
    hd_ev = float(ws_dcf["C18"].value)
    adv_ev = float(ws_comp["F24"].value)
    thales_net = float(ws_dcf["C17"].value)

    kv_lines = [
        ("Price (Nov. 27, 2026): ", f"€{curr_px:.2f}"),
        ("12M Target Price: ", f"€{pt_px:.2f} (+{upside:.1f}% / +{tot_ret:.1f}% TR)"),
        ("52-Week Range: ", "€264.20 – €361.80"),
        ("Market Cap: ", f"€{mcap/1000:.2f}B (€{mcap:,.1f}M)"),
        ("Headline Core EV: ", f"€{hd_ev/1000:.2f}B (2.4x LTM EBITDA)"),
        ("Adv.-Adj. Core EV: ", f"€{adv_ev/1000:.2f}B (9.1x LTM EBITDA)"),
        ("Thales 26.59% Stake: ", f"€{thales_net/1000:.2f}B net (€13.10B gross)"),
        ("Available Cash (H1 26): ", "€10.10B (€3.46B unencumbered)"),
        ("Order Backlog (H1 26): ", "€45.36B (208 Rafales, 83 Falcons)"),
        ("WACC / Terminal g: ", "8.91% / 2.50% (EUR)"),
    ]
    for k, v in kv_lines:
        rk = lp.add_run(k); rk.font.name = "Calibri"; rk.font.size = Pt(8.2); rk.font.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = lp.add_run(v + "\n"); rv.font.name = "Calibri"; rv.font.size = Pt(8.2); rv.font.color.rgb = DARK_RGB

    lp2 = lc.add_paragraph(); lp2.paragraph_format.space_before = Pt(3); lp2.paragraph_format.space_after = Pt(0); lp2.paragraph_format.line_spacing = 1.05
    ra = lp2.add_run("Prepared for Review By:\n[ANALYST NAME — REVIEW REQUIRED]\nStatus: DRAFT — INTERNAL REVIEW ONLY")
    ra.font.name = "Calibri"; ra.font.size = Pt(7.6); ra.font.italic = True; ra.font.color.rgb = SLATE_RGB

    # Right cell: Figure 1
    rp0 = rc.paragraphs[0]; rp0.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp0.paragraph_format.space_after = Pt(1)
    rp0.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.75))
    rp1 = rc.add_paragraph(); rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER; rp1.paragraph_format.space_after = Pt(0)
    rrs = rp1.add_run("Source: Yahoo Finance / Euronext Paris through 2026-11-27; internal draft model.")
    rrs.font.name = "Calibri"; rrs.font.size = Pt(7.2); rrs.font.italic = True; rrs.font.color.rgb = SLATE_RGB

    # Thesis Headline Bar
    th_tbl = doc.add_table(rows=1, cols=1)
    th_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tc = th_tbl.rows[0].cells[0]
    shade_cell(tc, SUBHDR_HEX)
    set_cell_margins(tc, 40, 40, 75, 75)
    pt_p = tc.paragraphs[0]; pt_p.paragraph_format.space_after = Pt(0)
    rth = pt_p.add_run("INITIATING COVERAGE — BUY (€377.00 PT, +23.0%) | Sovereign Rafale Ramp + Hard Thales/Cash Floor Overwhelm Temporary French Fiscal Noise")
    rth.font.name = "Calibri"; rth.font.size = Pt(9.2); rth.font.bold = True; rth.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiate Coverage at BUY with a €377.00 12-Month Target Price (+23.0% Price Upside / +24.6% Total Return).** At €306.40, Dassault Aviation trades at an unwarranted 44% discount to European defense and business-jet peers (9.1x Advance-Adjusted LTM Core EV/EBITDA vs. 16.2x peer median) even after excluding 100% of its €6.66B net customer-advance float and applying a 15% holding-company/tax discount to its €13.10B Thales stake. Our 50/50 blend of Advance-Adjusted Core DCF (€381.69/sh) and Conservative SOTP (€371.92/sh) supports €377.00/sh.",
        "**€45.4B Backlog (5.2x LTM Sales) Drives Multi-Year Rafale Production & Margin Inflection.** H1 2026 net sales jumped +46.0% YoY to €4.16B and IFRS Core EBIT surged +76.6% YoY to €328M (7.9% vs. 6.5% margin) on accelerating Rafale Export deliveries. With 208 Rafales and 83 Falcons in backlog, we model FY25A–FY30E revenue CAGR of 11.6% (€7.43B to €12.86B) and +340 bps Core EBIT margin expansion (8.6% to 12.0%) as Rafale output climbs from 26 to 42 units/yr and Falcon 10X R&D tapers post-June 2026 maiden flight [ASSUMPTION].",
        "**Hard Asset Valuation Floor & Rigorous Anti-Double-Counting of Customer Advances.** Dassault's 54.75M Thales shares (€145.93/sh net of 15% haircut) plus €42.57/sh of unencumbered net surplus cash back 61.5% of today's share price. To prevent double-counting customer prepayments, our DCF explicitly models -€2.50B of FY26E–FY30E working-capital advance unwind plus a -€3.50B residual advance reserve, while our SOTP credits €0 to the €6.66B customer-advance float.",
        "**Asymmetric Risk/Reward with Free Optionality on India (114) & Ukraine (16) vs. Key Risks.** Neither India's 114-Rafale MRFA direct negotiations nor Ukraine's 16-Rafale roadmap is in our Base Case (Bull Case €452/sh blended / €498/sh DCF). Primary risks include Tier-2/3 supply-chain delivery bottlenecks, persistence of France's corporate tax surcharge (€74M hit in H1 2026) amid 4.74% French 10Y OAT yields, Falcon 10X certification slippage past 2029, post-FCAS 6th-gen funding, and GIMD's 80.1% voting control.",
    ]
    for b in p1_bullets:
        add_bullet_p(doc, b, symbol="■ ", font_size=7.9, space_after=1.8)

    # Bottom Page 1 Compact Financial Summary Table (FY2023A – FY2027E)
    p1_cols = [3, 4, 5, 7, 8]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Key Financial & Valuation Metrics (EUR M, IFRS)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Consolidated Net Sales (IFRS)"] + [fmt_num(ws_is.cell(6, c).value, 1) for c in p1_cols],
        ["Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value, 1) for c in p1_cols],
        ["Core Operating Income (IFRS EBIT, ex-Thales)"] + [fmt_num(ws_is.cell(15, c).value, 1) for c in p1_cols],
        ["Core Operating Margin (%)"] + [fmt_pct(ws_is.cell(16, c).value, 1) for c in p1_cols],
        ["Core EBITDA (ex-Thales, SBC Expensed)"] + [fmt_num(ws_is.cell(17, c).value, 1) for c in p1_cols],
        ["Net Income Attributable to Parent (IFRS, incl. Thales)"] + [fmt_num(ws_is.cell(26, c).value, 1) for c in p1_cols],
        ["Diluted EPS — Statutory IFRS (€)"] + [f"€{ws_is.cell(29, c).value:.2f}" for c in p1_cols],
        ["Diluted EPS — Adjusted Non-IFRS (€)"] + [f"€{ws_is.cell(35, c).value:.2f}" for c in p1_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_num(ws_cf.cell(31, c).value, 1) for c in p1_cols],
        ["P/E (Statutory IFRS, x)"] + [f"{curr_px / ws_is.cell(29, c).value:.1f}x" for c in p1_cols],
        ["Advance-Adjusted Core EV / Core EBITDA (x)"] + [f"{adv_ev / ws_is.cell(17, c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows, bold_rows={0, 2, 4, 6, 7}, total_rows={10}, font_size=7.4,
        pad_v=14, col_widths=[3.10, 0.82, 0.82, 0.82, 0.82, 0.82],
        source="Dassault Aviation FY2024–FY2025 AFRs; FY26E–FY27E draft estimates [ASSUMPTION]; AM.PA close €306.40 (2026-11-27)."
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    add_section_heading(doc, "TABLE OF CONTENTS", level=1, page_break_before=True)
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Table of Contents page numbers are generated dynamically upon Word/LibreOffice field update. All forward projections are tagged [ASSUMPTION] and staged as an internal draft pending analyst sign-off.", font_size=8.5)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1, page_break_before=True)
    add_body_p(doc, "We initiate coverage on **Dassault Aviation S.A. (Euronext Paris: AM.PA)** with a **BUY** rating and a **12-Month Target Price of €377.00**, representing **+23.0% price appreciation** (+24.6% total return including the €4.78 FY26E dividend) from the November 27, 2026 closing price of **€306.40**. Dassault Aviation offers institutional investors an unusually asymmetric entry point into Europe's structural defense rearmament super-cycle paired with a premier large-cabin business-jet franchise, backed by an extraordinary liquid-asset floor (a 26.59% equity stake in Thales S.A. worth €13.10B gross / €11.13B net of a 15% holding-company/tax haircut plus €3.46B of unencumbered corporate surplus cash).")
    add_section_heading(doc, "1.1 Four Pillars of Our BUY Thesis", level=2)
    add_bullet_p(doc, "**Pillar 1 — Multi-Year Rafale Delivery Ramp & Margin Inflection:** As of June 30, 2026, Dassault Aviation holds a €45.36 billion firm IFRS 15 backlog (5.2x LTM revenue), including 208 Rafale fighters (165 Export across UAE, Indonesia, India Marine, and Serbia; 43 France) and 83 Falcon jets. H1 2026 sales jumped +46.0% YoY to €4,157M while IFRS Core EBIT rose +76.6% YoY to €328M (7.9% vs. 6.5% margin). Scaling Rafale production from 26 units (FY25A) to 42 units/yr (FY30E) alongside tapering Falcon 10X self-funded R&D expands Core Operating Margin by +340 bps from 8.6% to 12.0% and drives an 11.6% 5-year revenue CAGR [ASSUMPTION].")
    add_bullet_p(doc, "**Pillar 2 — Hard Liquid-Asset Floor Limits Downside:** Stripping out 100% of Dassault's €6,659M Net Customer-Advance Float leaves €3,456M of unencumbered cash (€3,248M net of €201M debt/leases and €7.5M NCI, or €42.57/sh). Added to the haircutted €11,132M Thales stake (€145.93/sh), non-operating liquid assets represent €188.50/sh — 61.5% of today's stock price — meaning investors buy Dassault's entire Core Aerospace franchise for just €8.99B (9.1x LTM Core EBITDA / 7.1x FY27E Core EBITDA vs. European defense peers at 16.2x).")
    add_bullet_p(doc, "**Pillar 3 — Rigorous Anti-Double-Counting Confirms Genuine Undervaluation:** We refuse to double-count Rafale prepayments. Our DCF explicitly deducts -€2.50B in working-capital advance unwind across FY26E–FY30E plus a -€3.50B Residual Encumbered Customer-Advance Reserve (€381.69/sh), while our SOTP strips out 100% of the €6.66B H1 net float (€371.92/sh). Even under an extreme stress test combining 100% float exclusion with a 25% Thales haircut, Base DCF value stands at €323.11/sh (+5.5% above spot).")
    add_bullet_p(doc, "**Pillar 4 — Unpriced Call Optionality on India (114 MRFA), Ukraine (16), & Falcon 10X:** Neither India's DAC direct negotiations for 114 Rafales nor Ukraine's July 2026 roadmap for 16 Rafales is included in our Base Case. Winning even a partial India MRFA award plus successful Falcon 10X commercialization post-2029 supports our Bull Case of €451.99/sh blended (€498.47/sh DCF, +62.7%), vs. a cushioned Bear Case of €308.23/sh blended (€278.14/sh DCF).")

    add_chart(doc, "chart_15_thales_book_vs_mtm_and_earnings_mix.png",
              "Figure 2 - Thales S.A. (HO.PA) 26.59% Stake Valuation Gap & Earnings Contribution",
              "Dassault Aviation FY2025 AFR Note 5 (pp. 203–205); HO.PA close €239.20 (2026-11-27); internal draft model.")
    add_chart(doc, "chart_13_available_cash_vs_customer_advance_float.png",
              "Figure 3 - Decomposing €10.1B Cash: Customer-Advance Float vs. Unencumbered Surplus Cash",
              "Dassault Aviation FY2024–FY2025 AFRs Note 9 & Note 14; H1 2026 Financial Release (p. 7).")

    add_section_heading(doc, "1.2 Key Investment Risks & Disconfirming Evidence", level=2)
    render_md_block(doc, res_sections.get("9. RISK ASSESSMENT", ""))

    # =========================================================================
    # SECTION 2: COMPANY 101 (TASK 1 PROSE VERBATIM + INLINE CHARTS)
    # =========================================================================
    add_section_heading(doc, "2. COMPANY OVERVIEW & BUSINESS PROFILE (COMPANY 101)", level=1, page_break_before=True)

    company_map = [
        ("2.1 Company Overview", "1. COMPANY OVERVIEW", None),
        ("2.2 Company History & Strategic Evolution", "2. COMPANY HISTORY", None),
        ("2.3 Management Team & Corporate Governance", "3. MANAGEMENT TEAM & CORPORATE GOVERNANCE",
         ("chart_08_shareholder_ownership_governance.png", "Figure 4 - Ownership & Voting Control Structure (GIMD 80.1% Voting Control)", "Dassault Aviation FY2025 AFR Note 10.1 (p. 209).")),
        ("2.4 Products & Services", "4. PRODUCTS & SERVICES",
         ("chart_05_aircraft_deliveries_ramp.png", "Figure 5 - Annual Aircraft Deliveries Ramp: Rafale vs. Falcon (FY2022A–FY2030E)", "Dassault Aviation FY2023–FY2025 AFRs; FY26E Guidance; FY27E–FY30E [ASSUMPTION].")),
        ("2.5 Customers & Go-to-Market", "5. CUSTOMERS & GO-TO-MARKET",
         ("chart_07_backlog_composition_h1_2026.png", "Figure 6 - Firm Backlog Composition (H1 2026, €45.4B) & Note 24 Maturity Profile", "Dassault Aviation H1 2026 Release (p. 5) & FY2025 AFR Note 24 (p. 225).")),
        ("2.6 Industry Overview", "6. INDUSTRY OVERVIEW",
         ("chart_06_order_intake_and_backlog.png", "Figure 7 - Consolidated Order Intake & IFRS 15 Order Backlog (FY2022A–FY2030E)", "Dassault Aviation FY2024–FY2025 AFRs; FY26E–FY30E Base Case [ASSUMPTION].")),
        ("2.7 Competitive Landscape", "7. COMPETITIVE LANDSCAPE", None),
        ("2.8 Market Opportunity (TAM / SAM)", "8. MARKET OPPORTUNITY (TAM)", None),
    ]
    for sec_title, md_key, ch_info in company_map:
        add_section_heading(doc, sec_title, level=2)
        render_md_block(doc, res_sections.get(md_key, ""))
        if ch_info:
            add_chart(doc, ch_info[0], ch_info[1], ch_info[2])

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS", level=1, page_break_before=True)

    add_section_heading(doc, "3.1 Historical Financial Performance (FY2022A–FY2025A & LTM H1 2026A)", level=2)
    add_body_p(doc, "Dassault Aviation's historical revenue trajectory reflects the timing of large sovereign Rafale delivery tranches overlaid with post-2022 aerospace supply-chain normalization. After delivering €6,949.9M of IFRS net sales in FY2022A (14 Rafales including 13 Export + 32 Falcons), revenue temporarily dipped to €4,804.9M in FY2023A (-30.9% YoY) due to low Export Rafale deliveries (only 2 units) and Falcon supply-chain disruptions (26 vs. 35 guided). A decisive industrial inflection began in FY2024A (€6,239.7M, +29.9% YoY on 21 Rafales and 31 Falcons), accelerated in FY2025A (€7,426.0M, +19.0% YoY on 26 Rafales and 37 Falcons), and surged in H1 2026 (+46.0% YoY to €4,157.1M on 12 Rafales and 13 Falcons), pushing LTM H1 2026 revenue to a record **€8,729.5M**. Core IFRS operating margin expanded steadily from 7.3% in FY2023A to 8.6% in FY2025A and 9.0% in LTM H1 2026A despite absorbing €389.5M of self-financed R&D in FY2025A and €204.0M of French employee profit-sharing.")

    add_chart(doc, "chart_02_revenue_and_growth.png",
              "Figure 8 - Consolidated IFRS Revenue & YoY Growth (FY2022A–FY2030E)",
              "Dassault Aviation FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 9 - Revenue by Activity / Product Line (Defense Export, Defense France, Falcon)",
              "Dassault Aviation Note 15 FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 10 - Consolidated Revenue by Geography: Export vs. France (FY2022A–FY2030E)",
              "Dassault Aviation Note 15 FY2024–FY2025 AFRs; FY2026E–FY2030E Base Case [ASSUMPTION].")

    # Full Consolidated Income Statement Table (FY22A..FY30E excl. LTM for clean 9-col fit!)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_hdrs = ["IFRS Income Statement (EUR M)"] + [ws_is.cell(5, c).value for c in ann_cols]
    is_table_rows = [
        ["Defense Export Revenue"] + [fmt_num(ws_rev.cell(18, c).value) for c in ann_cols],
        ["Defense France Revenue"] + [fmt_num(ws_rev.cell(19, c).value) for c in ann_cols],
        ["Falcon Civil & Mission Revenue"] + [fmt_num(ws_rev.cell(23, c).value) for c in ann_cols],
        ["Total Consolidated Net Sales (IFRS)"] + [fmt_num(ws_is.cell(6, c).value) for c in ann_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in ann_cols],
        ["Gross Profit (IFRS)"] + [fmt_num(ws_is.cell(9, c).value) for c in ann_cols],
        ["Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in ann_cols],
        ["Self-Financed R&D Expense"] + [fmt_num(ws_is.cell(11, c).value) for c in ann_cols],
        ["SG&A, Profit-Sharing & Other OpEx (incl. SBC)"] + [fmt_num(ws_is.cell(12, c).value) for c in ann_cols],
        ["Depreciation & Amortization (D&A)"] + [fmt_num(ws_is.cell(13, c).value) for c in ann_cols],
        ["Core Operating Income (IFRS EBIT, ex-Thales)"] + [fmt_num(ws_is.cell(15, c).value) for c in ann_cols],
        ["Core Operating Margin (%)"] + [fmt_pct(ws_is.cell(16, c).value) for c in ann_cols],
        ["Core EBITDA (ex-Thales, SBC Expensed)"] + [fmt_num(ws_is.cell(17, c).value) for c in ann_cols],
        ["Core EBITDA Margin (%)"] + [fmt_pct(ws_is.cell(18, c).value) for c in ann_cols],
        ["Net Financial Income / (Expense)"] + [fmt_num(ws_is.cell(19, c).value) for c in ann_cols],
        ["Income Tax Expense (IFRS)"] + [fmt_num(ws_is.cell(21, c).value) for c in ann_cols],
        ["Share in Net Income of Associates (Thales)"] + [fmt_num(ws_is.cell(23, c).value) for c in ann_cols],
        ["Net Income Attributable to Parent (IFRS)"] + [fmt_num(ws_is.cell(26, c).value) for c in ann_cols],
        ["Diluted EPS — Statutory IFRS (€)"] + [f"€{ws_is.cell(29, c).value:.2f}" for c in ann_cols],
        ["Adjusted Net Income (Non-IFRS)"] + [fmt_num(ws_is.cell(34, c).value) for c in ann_cols],
        ["Diluted EPS — Adjusted Non-IFRS (€)"] + [f"€{ws_is.cell(35, c).value:.2f}" for c in ann_cols],
    ]
    add_styled_table(
        doc, ann_hdrs, is_table_rows, bold_rows={3, 5, 10, 12, 17, 19}, total_rows={10, 17, 18}, font_size=7.0,
        caption="Table 1 - Consolidated Income Statement (Statutory IFRS Primary & Adjusted Non-IFRS Memo, FY2022A–FY2030E)",
        source="Dassault Aviation FY2024–FY2025 AFRs; AM.PA_Financial_Model_2026-11-30.xlsx (Income Statement tab) [ASSUMPTION]."
    )

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    add_bullet_p(doc, "**Defense Export (+22.0% FY26E, +22.5% FY27E, moderating to +7.5% FY30E):** Anchored by 165 export Rafales in H1 2026 backlog, initial UAE F4 handovers commencing late 2026, Indonesia tranche execution, and India 26 Rafale Marine deliveries. Total Rafale deliveries scale from 28 (FY26E guidance) to 34 (FY27E), 38 (FY28E), 40 (FY29E), and 42 (FY30E) — conservatively below management's 4/month (48/yr) theoretical ceiling.")
    add_bullet_p(doc, "**Defense France (+6.0% FY26E moderating to +3.5% FY30E):** Reflects steady domestic Batch 5 Rafale deliveries (~10–12/yr), high-margin Ravel/Balzac/OCEAN MCO sustainment, and Rafale F4/F5 + sovereign combat drone development following the H1 2026 FCAS halt.")
    add_bullet_p(doc, "**Falcon Civil & Mission Aircraft (+13.0% FY26E, +10.5% FY27E, +11.0% FY29E on 10X EIS):** Deliveries rise from 37 (FY25A) to 40 (FY26E guidance), 42 (FY27E), 44 (FY28E), 48 (FY29E as Falcon 10X enters service), and 52 (FY30E), supported by recurring ExecuJet/DFS/DABS MRO.")
    add_bullet_p(doc, "**Operating Leverage (+340 bps Core EBIT Margin Expansion to 12.0% by FY30E):** Gross margin expands +250 bps from 33.5% (FY25A) to 36.0% (FY30E) on higher-margin Rafale Export mix and industrial plant absorption. Self-financed R&D tapers from 5.2% of revenue (FY25A) to 3.8% (FY26E, matching H1 2026's €131M run-rate) and 3.0% by FY30E post-Falcon 10X certification, while SG&A/profit-sharing/SBC stays disciplined at 18.2%–18.5% of sales.")
    add_bullet_p(doc, "**Taxes, CapEx & Customer-Advance Working Capital Unwind:** Effective tax rate reflects France's corporate tax surcharge in FY26E (31.5%) and partial carryover in FY27E (27.5%) before normalizing to 26.0% (vs. 25.83% French statutory). CapEx runs at 3.0% of sales in FY26E–FY27E (Mérignac & Make-in-India capacity), moderating to 2.5% by FY30E. Crucially, we model **-€2,500M of cumulative working-capital outflow (ΔNWC)** over FY26E–FY30E (-€250M, -€650M, -€750M, -€650M, -€200M) as prepaid Rafale customer advances unwind.")

    add_chart(doc, "chart_10_gross_and_ebit_margin_bridge.png",
              "Figure 11 - Core Aerospace Margin Trajectory: Gross, Core EBITDA & Core EBIT (FY2022A–FY2030E)",
              "Dassault Aviation FY2024–FY2025 AFRs; FY26E–FY30E Base Case (Thales excluded, SBC expensed) [ASSUMPTION].")
    add_chart(doc, "chart_11_rd_intensity_and_operating_leverage.png",
              "Figure 12 - Self-Financed R&D Tapering (Falcon 10X) Driving Core EBIT Leverage",
              "Dassault Aviation Note 18 FY2024–FY2025 AFRs; H1 2026 Release; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_12_fcf_and_nwc_advance_unwind.png",
              "Figure 13 - Cash Flow Dynamics: CFO, Customer-Advance Unwind (ΔNWC) & Levered FCF",
              "Dassault Aviation Cash Flow Statement FY2024–FY2025 AFRs; FY26E–FY30E Base Case [ASSUMPTION].")
    add_chart(doc, "chart_16_eps_ifrs_vs_adjusted.png",
              "Figure 14 - Statutory IFRS vs. Adjusted Non-IFRS Diluted EPS & Cash DPS (FY2022A–FY2030E)",
              "Dassault Aviation FY2024–FY2025 AFRs Note 21 & Sec. 1.1.3; FY26E–FY30E Base Case [ASSUMPTION].")

    # Cash Flow Summary Table
    cf_hdrs = ["Cash Flow Summary (EUR M)"] + [ws_cf.cell(5, c).value for c in ann_cols]
    cf_rows = [
        ["Consolidated Net Income (IFRS)"] + [fmt_num(ws_cf.cell(6, c).value) for c in ann_cols],
        ["Less: Equity Associates NI (Non-Cash)"] + [fmt_num(ws_cf.cell(7, c).value) for c in ann_cols],
        ["Plus: Dividends Received from Thales"] + [fmt_num(ws_cf.cell(8, c).value) for c in ann_cols],
        ["Plus: D&A + SBC + Other Non-Cash"] + [fmt_num(ws_cf.cell(9, c).value + ws_cf.cell(10, c).value + ws_cf.cell(11, c).value) for c in ann_cols],
        ["Working Capital & Customer Advances (ΔNWC)"] + [fmt_num(ws_cf.cell(12, c).value) for c in ann_cols],
        ["Cash Flow from Operating Activities (CFO)"] + [fmt_num(ws_cf.cell(13, c).value) for c in ann_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_num(ws_cf.cell(17, c).value) for c in ann_cols],
        ["Levered Free Cash Flow (CFO - CapEx)"] + [fmt_num(ws_cf.cell(31, c).value) for c in ann_cols],
        ["Share Repurchases (Treasury Shares)"] + [fmt_num(ws_cf.cell(21, c).value) for c in ann_cols],
        ["Dividends Paid to Shareholders"] + [fmt_num(ws_cf.cell(22, c).value) for c in ann_cols],
        ["Ending Cash & Cash Equivalents (BS Tied)"] + [fmt_num(ws_cf.cell(27, c).value) for c in ann_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows, bold_rows={5, 7, 10}, total_rows={5, 7}, font_size=7.0,
        caption="Table 2 - Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2022A–FY2030E)",
        source="Dassault Aviation FY2024–FY2025 AFRs; AM.PA_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION]."
    )

    add_section_heading(doc, "3.3 Scenario Analysis (Bear / Base / Bull)", level=2)
    add_body_p(doc, "Our integrated workbook features a single dynamic Case switch (Scenarios!C5: 1=Bear, 2=Base, 3=Bull) driving revenue growth, margins, working-capital advance unwind, and valuation parameters simultaneously across all statements. In our **Bear Case (20% weight)**, Tier-2/3 supply constraints cap Rafale output at 32/yr, Falcon 10X slips to 2030, no India/Ukraine export wins occur, and customer advances unwind by -€3.50B (5.5% 5Y revenue CAGR, 9.4% FY30E EBIT margin, €278.14 DCF / €308.23 blended). In our **Bull Case (20% weight)**, India signs an initial tranche of the 114-Rafale MRFA deal alongside Ukraine's 16 Rafales, pushing Rafale deliveries to 52/yr via Mérignac + Make-in-India assembly and cushioning advance unwind to -€0.70B (16.2% 5Y revenue CAGR, 13.7% FY30E EBIT margin, €498.47 DCF / €451.99 blended).")
    add_chart(doc, "chart_14_scenario_revenue_and_ebit.png",
              "Figure 15 - Bear / Base / Bull Scenario Trajectories (Revenue & Core EBIT, FY2026E–FY2030E)",
              "Internal draft model (AM.PA_Financial_Model_2026-11-30.xlsx, Scenarios tab) [ASSUMPTION].")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (TASK 3 + CHARTS 28-32)
    # =========================================================================
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET (€377.00 — BUY)", level=1, page_break_before=True)

    for sec_k in [
        "1. MARKET DATA, SHARE COUNT & DUAL EV BRIDGE (AS OF NOVEMBER 27, 2026)",
        "3. DISCOUNTED CASH FLOW (DCF) VALUATION (50% WEIGHT)",
    ]:
        if sec_k in val_sections:
            add_section_heading(doc, sec_k.title(), level=2)
            render_md_block(doc, val_sections[sec_k])

    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 16 - Advance-Adjusted Core DCF Sensitivity Analysis (WACC vs. Terminal Growth g, €/Share)",
              "Internal draft model (DCF!B61:G66); boxed center cell = €381.69 Base Case [ASSUMPTION].", width_in=5.5)
    add_chart(doc, "chart_29_sotp_and_dcf_value_bridge_waterfall.png",
              "Figure 17 - Per-Share Intrinsic Value Bridge Waterfall (Advance-Adjusted Core DCF)",
              "Internal draft model (DCF!E47:E54); zero double-counting of Thales & Rafale customer advances [ASSUMPTION].")

    if "4. COMPARABLE COMPANIES & SUM-OF-THE-PARTS (SOTP) VALUATION (50% WEIGHT)" in val_sections:
        add_section_heading(doc, "4.3 Comparable Companies & Conservative SOTP Valuation (50% Weight)", level=2)
        render_md_block(doc, val_sections["4. COMPARABLE COMPANIES & SUM-OF-THE-PARTS (SOTP) VALUATION (50% WEIGHT)"])

    add_chart(doc, "chart_30_comps_margin_vs_multiple_scatter.png",
              "Figure 18 - Peer Valuation vs. Profitability: LTM EBITDA Margin vs. EV/EBITDA",
              "Yahoo Finance market data (2026-11-27 close, EUR-standardized); AM.PA LTM H1 2026 IFRS.")
    add_chart(doc, "chart_31_peer_ev_ebitda_comparison.png",
              "Figure 19 - European Defense & Business Jet Peer Multiples Comparison (LTM EV/EBITDA & Fwd P/E)",
              "Yahoo Finance as of 2026-11-27 close (EUR-standardized); AM.PA internal draft model.")

    if "5. VALUATION RECONCILIATION, SCENARIOS & PRICE TARGET" in val_sections:
        add_section_heading(doc, "4.4 Valuation Reconciliation, Football Field & Price Target", level=2)
        render_md_block(doc, val_sections["5. VALUATION RECONCILIATION, SCENARIOS & PRICE TARGET"])

    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 20 - Valuation Football Field & 12-Month Target Price Summary (€/Share)",
              "Internal draft valuation model (Valuation Summary tab); Yahoo Finance 52W range through 2026-11-27 [ASSUMPTION].")

    if "6. UPCOMING CATALYSTS & KEY RISKS TO TARGET" in val_sections:
        add_section_heading(doc, "4.5 Upcoming Catalysts & Key Risks to Target", level=2)
        render_md_block(doc, val_sections["6. UPCOMING CATALYSTS & KEY RISKS TO TARGET"])

    # =========================================================================
    # APPENDICES (MANDATORY: EXTENDED TABLES, HYPERLINK SOURCES, DISCLOSURES)
    # =========================================================================
    add_section_heading(doc, "APPENDIX A: CONSOLIDATED BALANCE SHEET & CUSTOMER-ADVANCE FLOAT TABLE", level=1, page_break_before=True)
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_hdrs = ["Balance Sheet (EUR M, IFRS)"] + [ws_bs.cell(5, c).value for c in bs_cols]
    bs_rows = [
        ["Goodwill & Intangibles"] + [fmt_num(ws_bs.cell(6, c).value + ws_bs.cell(7, c).value) for c in bs_cols],
        ["Net PP&E"] + [fmt_num(ws_bs.cell(8, c).value) for c in bs_cols],
        ["Equity Associates (Thales Carrying Value)"] + [fmt_num(ws_bs.cell(9, c).value) for c in bs_cols],
        ["Total Non-Current Assets"] + [fmt_num(ws_bs.cell(11, c).value) for c in bs_cols],
        ["Inventories & Work-in-Progress"] + [fmt_num(ws_bs.cell(12, c).value) for c in bs_cols],
        ["Advances Paid to Suppliers"] + [fmt_num(ws_bs.cell(14, c).value) for c in bs_cols],
        ["Cash & Short-Term Financial Assets"] + [fmt_num(ws_bs.cell(39, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_num(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Total Borrowings & Leases (Debt)"] + [fmt_num(ws_bs.cell(40, c).value) for c in bs_cols],
        ["Contract Liabilities (Customer Advances)"] + [fmt_num(ws_bs.cell(25, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_num(ws_bs.cell(29, c).value) for c in bs_cols],
        ["Total Shareholders' Equity (incl. NCI)"] + [fmt_num(ws_bs.cell(34, c).value) for c in bs_cols],
        ["Balance Check (Assets - L&E = 0.00)"] + [fmt_num(ws_bs.cell(36, c).value, 2) for c in bs_cols],
        ["Memo: Net Customer-Advance Float"] + [fmt_num(ws_bs.cell(43, c).value) for c in bs_cols],
        ["Memo: Unencumbered Surplus Cash"] + [fmt_num(ws_bs.cell(44, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows, bold_rows={3, 7, 10, 11, 13, 14}, total_rows={7, 12, 14}, font_size=6.6,
        caption="Table A1 - Consolidated IFRS Balance Sheet & Customer-Advance Float Decomposition (FY2022A–FY2030E)",
        source="Dassault Aviation FY2024–FY2025 AFRs; H1 2026 Financial Release; AM.PA_Financial_Model_2026-11-30.xlsx."
    )

    add_section_heading(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    refs = [
        ("Dassault Aviation 2025 Annual Financial Report (Published March 13, 2026)",
         "https://www.dassault-aviation.com/wp-content/blogs.dir/2/files/2026/03/2025.12_Rapport_Annuel_v11.03.26_EN.pdf"),
        ("Dassault Aviation 2026 First Half-Year Results Financial Release (Published July 22, 2026)",
         "https://www.dassault-aviation.com/wp-content/blogs.dir/2/files/2026/07/2026-first-half-year-Results-Financial-Release.pdf"),
        ("Dassault Aviation 2024 Annual Financial Report (Published March 27, 2025)",
         "https://www.dassault-aviation.com/wp-content/blogs.dir/2/files/2025/03/Dassault_Aviation_RFA_EN_v270325.pdf"),
        ("Dassault Aviation AMF Monthly Shares & Voting Rights Disclosure as of Oct. 31, 2026 (Published Nov. 4, 2026)",
         "https://www.globenewswire.com/news-release/2026/11/04/3395478/0/en/dassault-aviation-total-number-of-shares-and-voting-rights-31-10-26.html"),
        ("Thales Group Investor Relations — Shareholding Structure (Accessed Nov. 27, 2026)",
         "https://www.thalesgroup.com/en/investor-relations/share-and-shareholding"),
        ("Goldwasser Exchange — Euro Area Sovereign Yields (German 10Y Bund 3.26% / French 10Y OAT 4.74%, Nov. 27, 2026)",
         "https://www.goldwasserexchange.be/en/news/long-term-rates-this-friday-yields-turn-higher-as-french-debt-awaits-s-and-p-2026-11-27_45192504-7fa9-4628-a64f-a49280ee97a7"),
        ("Research and Markets — Global Business Jets Market Report 2026–2030 (Published Jan. 2026)",
         "https://www.researchandmarkets.com/reports/5751770/business-jets-market-report"),
        ("AIN Online — Éric Trappier Takes the Reins at Groupe Industriel Marcel Dassault (Jan. 9, 2025)",
         "https://www.ainonline.com/aviation-news/aerospace/2025-01-09/eric-trappier-takes-reins-head-dassault-group"),
        ("Meta-Defense — Rafale F5, UAE Cooperation & India 114-Rafale Negotiations (Nov. 22, 2026)",
         "https://meta-defense.fr/en/2026/11/22/rafale-f5-uae-return-dassault-strategy/"),
    ]
    for idx, (label, url) in enumerate(refs, start=1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run(f"{idx}. {label}: ")
        r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)
    add_body_p(doc, "10. Yahoo Finance / Euronext Paris Live Market Data (AM.PA, HO.PA, SAF.PA, AIR.PA, BA.L, RHM.DE, LDO.MI, GD, BBD-B.TO, TXT, EURUSD=X, EURGBP=X, EURCAD=X), as of November 27, 2026 closing prices.", font_size=8.8)

    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    add_body_p(doc, "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst, supervisory analyst, or compliance officer. It must not be distributed externally or published prior to formal human review and approval.", font_size=8.8)
    add_body_p(doc, "**Not Investment Advice:** This draft report is prepared solely for internal informational and analytical review purposes. It does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security (including Dassault Aviation S.A. [AM.PA] or Thales S.A. [HO.PA]). Investing in public equities involves material risk, including possible loss of principal.", font_size=8.8)
    add_body_p(doc, "**Data Provenance, GAAP/IFRS Separation & Assumption Notice:** Historical financial figures are sourced from Dassault Aviation S.A.'s audited IFRS Annual Financial Reports (FY2024, FY2025), H1 2026 Half-Year Financial Release (July 22, 2026), and AMF regulated disclosures. Statutory IFRS metrics are explicitly separated from management Adjusted Non-IFRS metrics throughout. Forward projections, WACC parameters, customer-advance unwind schedules, and holding-company discounts represent illustrative analyst estimates ([ASSUMPTION]) subject to human verification. Unverified or undisclosed items are labeled [UNSOURCED].", font_size=8.8)
    add_body_p(doc, "**Rating Scale Definition:** BUY (>= +15.0% expected 12-month price return), HOLD (-10.0% to +15.0%), SELL (<= -10.0%).", font_size=8.8)
    add_styled_table(
        doc,
        ["Review Role", "Assigned Reviewer / Status", "Review Date"],
        [
            ["Lead Research Analyst", "[ANALYST NAME — REVIEW REQUIRED]", "[DATE]"],
            ["Supervisory Analyst / Compliance", "[SUPERVISORY REVIEW — PENDING]", "[DATE]"],
            ["Document Classification", "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", "2026-11-30"],
        ],
        bold_rows={2}, font_size=8.5
    )

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX draft to {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.0f} KB)")


if __name__ == "__main__":
    main()
