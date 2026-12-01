#!/usr/bin/env python3
"""Programmatic Institutional DOCX Assembly for CarGurus, Inc. (NASDAQ: CARG) Initiating Coverage.

Integrates:
  - Task 1 prose: research/companies/CARG/reports/CARG_Research_Document_2026-11-30.md
  - Tasks 2 & 3 recalculated workbook: research/companies/CARG/models/CARG_Financial_Model_2026-11-30.xlsx
  - Task 3 valuation prose: research/companies/CARG/reports/CARG_Valuation_Analysis_2026-11-30.md
  - Task 4 24 institutional 300 DPI PNG charts: research/companies/CARG/reports/charts/
  - Mandatory Appendices (Extended Tables, Clickable Data Sources, Disclosures & Disclaimers)

Output:
  research/companies/CARG/reports/CARG_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
CARG_DIR = REPO_ROOT / "research" / "companies" / "CARG"
MODEL_XLSX = CARG_DIR / "models" / "CARG_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = CARG_DIR / "reports" / "CARG_Research_Document_2026-11-30.md"
VALUATION_MD = CARG_DIR / "reports" / "CARG_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = CARG_DIR / "reports" / "charts"
OUT_DOCX = CARG_DIR / "reports" / "CARG_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F7F9FC"
GREY_HEX = "F2F2F2"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x2E, 0x7D, 0x32)


def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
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


def add_hyperlink(paragraph, text: str, url: str) -> None:
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri")
    r_pr.append(rFonts)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color"); color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(color); r_pr.append(u)
    new_run.append(r_pr)
    t = OxmlElement("w:t"); t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_field(run, field_instruction: str) -> None:
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = f" {field_instruction} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, fld_end])


def add_rich_runs(paragraph, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly so ZERO raw markdown tokens survive into DOCX."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Split on **bold** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = paragraph.add_run(part[2:-2])
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            # Handle *italic*
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = paragraph.add_run(sp[1:-1])
                    r.italic = True
                else:
                    r = paragraph.add_run(sp)
                r.font.name = "Calibri"
                r.font.size = Pt(base_size)
                r.font.color.rgb = base_color


def add_sec_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_heading(title.replace("`", "").replace("**", ""), level=level)
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(13.5 if level == 1 else (11.2 if level == 2 else 10.2))
        run.bold = True


def add_body_p(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet_p(doc: Document, text: str, symbol: str = "•", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(f"{symbol} ")
    r_sym.font.name = "Calibri"; r_sym.font.size = Pt(size); r_sym.bold = True; r_sym.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 5.9) -> None:
    img_path = CHARTS_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap_p = doc.add_paragraph()
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(2)
    cap_p.paragraph_format.keep_with_next = True
    r = cap_p.add_run(caption)
    r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    rs = src_p.add_run(f"Source: {source}")
    rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = MUTED_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    title: str | None = None,
    source: str | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
) -> None:
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        rt = tp.add_run(title)
        rt.bold = True; rt.font.name = "Calibri"; rt.font.size = Pt(9.5); rt.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    highlight_rows = highlight_rows or set()

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[1 + i]
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "").replace("*", "")
            r = p.add_run(clean_v)
            r.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for j, w in enumerate(col_widths):
                row_obj.cells[j].width = Inches(w)

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        rs = sp.add_run(f"Source: {source}")
        rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(7.8); rs.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown text into top-level ## sections."""
    sections: dict[str, list[str]] = {}
    cur = "_PREAMBLE"
    sections[cur] = []
    for line in md_text.splitlines():
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Convert markdown paragraphs, subheadings, bullets, and pipe tables into native Word elements."""
    i = 0
    while i < len(lines):
        l = lines[i].strip()
        if not l or l == "---":
            i += 1
            continue
        if l.startswith("### "):
            add_sec_heading(doc, l[4:].strip(), level=2)
            i += 1
        elif l.startswith("#### "):
            add_sec_heading(doc, l[5:].strip(), level=3)
            i += 1
        elif l.startswith("|"):
            # Collect pipe table
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 2:
                hdrs = [c.strip().replace("**", "").replace("`", "") for c in tbl_lines[0].strip("|").split("|")]
                body = []
                hi = set()
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        if any(k in cells[0].lower() for k in ["total", "blended", "median", "cargurus", "probability-weighted"]):
                            hi.add(len(body))
                        body.append(cells)
                if body:
                    add_styled_table(doc, hdrs, body, highlight_rows=hi, font_size=7.8)
        elif re.match(r"^[-*•]\s+", l):
            add_bullet_p(doc, re.sub(r"^[-*•]\s+", "", l))
            i += 1
        elif re.match(r"^\d+\.\s+", l):
            m = re.match(r"^(\d+\.)\s+(.*)", l)
            if m:
                add_bullet_p(doc, m.group(2), symbol=m.group(1))
            i += 1
        elif l.startswith("*Source:") and l.endswith("*"):
            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0); sp.paragraph_format.space_after = Pt(4)
            rs = sp.add_run(l.strip("*").replace("`", ""))
            rs.italic = True; rs.font.name = "Calibri"; rs.font.size = Pt(8.0); rs.font.color.rgb = MUTED_RGB
            i += 1
        else:
            add_body_p(doc, l)
            i += 1


def fmt_m(v: Any, dec: int = 1) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.{dec}f})" if v < 0 else f"${v:,.{dec}f}"


def fmt_pct(v: Any, dec: int = 1) -> str:
    if v is None or isinstance(v, str):
        return "—"
    return f"{float(v) * 100:.{dec}f}%"


def fmt_x(v: Any) -> str:
    if v is None or isinstance(v, str):
        return "NM"
    return f"{float(v):.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    rev_s = wb["Revenue Model"]
    is_s = wb["Income Statement"]
    cf_s = wb["Cash Flow Statement"]
    bs_s = wb["Balance Sheet"]
    sc_s = wb["Scenarios"]
    wacc_s = wb["WACC"]
    dcf_s = wb["DCF"]
    comp_s = wb["Comparable Companies"]
    val_s = wb["Valuation Summary"]

    doc = Document()
    # Page setup: Letter, 0.75" left/right, 0.70" top/bottom (usable width = 7.0", keep charts <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.top_margin = Inches(0.68)
        sec.bottom_margin = Inches(0.68)
        sec.different_first_page_header_footer = False

        # Header
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CarGurus, Inc. (NASDAQ: CARG)  |  Initiating Coverage — DRAFT (Not Investment Advice)  |  November 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = MUTED_RGB

        # Footer with Draft Notice + Page X of Y
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)        Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(8.0); fr1.font.color.rgb = MUTED_RGB
        r_pg = fp.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(8.0); r_pg.font.color.rgb = MUTED_RGB
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of "); fr2.font.name = "Calibri"; fr2.font.size = Pt(8.0); fr2.font.color.rgb = MUTED_RGB
        r_np = fp.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(8.0); r_np.font.color.rgb = MUTED_RGB
        add_field(r_np, "NUMPAGES")

    # Default Normal style = Calibri 9.5pt
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE FRONT PAGE (Dense Institutional Tearsheet)
    # =========================================================================
    # Prominent Draft Banner
    ban_tbl = doc.add_table(rows=1, cols=1)
    ban_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ban = ban_tbl.cell(0, 0)
    set_cell_shading(c_ban, "C00000")
    set_cell_margins(c_ban, top=35, bottom=35, left=80, right=80)
    bp = c_ban.paragraphs[0]; bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0); bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.bold = True; br.font.name = "Calibri"; br.font.size = Pt(9.0); br.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Masthead Table: Title Left | Rating & Target Right
    spot = float(dcf_s["C8"].value)
    tp_rnd = float(val_s["C10"].value)
    tp_raw = float(val_s["C9"].value)
    imp_ret = float(val_s["C11"].value)
    rating = str(val_s["C12"].value)
    mcap = float(dcf_s["C14"].value)
    ev_cur = float(dcf_s["C20"].value)
    cash_cur = float(dcf_s["C18"].value)
    dil_sh = float(dcf_s["C13"].value)

    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.cell(0, 0), mast.cell(0, 1)
    c_l.width = Inches(4.55); c_r.width = Inches(2.45)
    set_cell_shading(c_l, NAVY_HEX); set_cell_shading(c_r, SUBHDR_HEX)
    set_cell_margins(c_l, top=75, bottom=75, left=100, right=80)
    set_cell_margins(c_r, top=65, bottom=65, left=80, right=80)

    pl = c_l.paragraphs[0]; pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(2)
    rl0 = pl.add_run("INITIATING COVERAGE  |  U.S. INTERNET & AUTOMOTIVE MARKETPLACES\n")
    rl0.font.name = "Calibri"; rl0.font.size = Pt(8.5); rl0.bold = True; rl0.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl1 = pl.add_run("CarGurus, Inc. (NASDAQ: CARG)\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(18.0); rl1.bold = True; rl1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    rl2 = pl.add_run("Post-CarOffer Pure-Play Inflection, AI Dealer Suite & Share Cannibalization at 10.8x GAAP EBITDA")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(9.5); rl2.italic = True; rl2.font.color.rgb = RGBColor(0xE8, 0xF0, 0xF8)

    pr = c_r.paragraphs[0]; pr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {rating.upper()}\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13.5); rr1.bold = True; rr1.font.color.rgb = GREEN_RGB
    rr2 = pr.add_run(f"12M Price Target: ${tp_rnd:.2f}\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11.5); rr2.bold = True; rr2.font.color.rgb = NAVY_RGB
    rr3 = pr.add_run(f"Current Price (2026-11-27): ${spot:.2f}\nImplied 12M Return: {imp_ret*100:+.1f}% (Unrounded: ${tp_raw:.2f})")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.5); rr3.font.color.rgb = DARK_RGB

    # Key Market & Coverage Metadata Strip
    meta_p = doc.add_paragraph()
    meta_p.paragraph_format.space_before = Pt(4); meta_p.paragraph_format.space_after = Pt(4)
    add_rich_runs(
        meta_p,
        f"**Date:** November 30, 2026 (Market Anchor: Nov 27, 2026)  |  **Analyst:** [ANALYST NAME — REVIEW REQUIRED]  |  "
        f"**52W Range:** $26.39–$41.22  |  **Diluted Mkt Cap:** ${mcap:,.1f}M ({dil_sh:.2f}M sh)  |  "
        f"**EV:** ${ev_cur:,.1f}M (${cash_cur:.1f}M Cash, $0.0M Debt)",
        base_size=8.2, base_color=MUTED_RGB,
    )

    # 4 Quantified Square-Bullet Thesis Takeaways
    add_bullet_p(doc, "**Initiate at Buy with $44.00 12-Month Target (+33.2% Upside):** At $33.04 (10.8x LTM GAAP EV/EBITDA, 8.4x FY26E Adj. EBITDA, 8.1% LTM Post-SBC FCF Yield), CARG prices in severe AI-search and Amazon Autos disruption despite crossing $1.0B pure-play marketplace revenue (+11.8% FY26E YoY) with 92.1% gross margins and zero debt.", symbol="■", size=8.4)
    add_bullet_p(doc, "**CarOffer Exit Unlocks Clean Pure-Play Inflection:** Management completed the wind-down and abandonment of CarOffer on December 31, 2025 ($0.0M discontinued ops in 9M'26 vs. -$107.8M FY24 / -$40.8M FY25). Lapping Q1'26's one-time $20.2M Cambridge lease impairment and 2026 Guru AI/brand launch spend drives +390 bps GAAP EBIT margin expansion in FY27E (24.2% to 28.1%, reaching 32.6% by FY30E).", symbol="■", size=8.4)
    add_bullet_p(doc, "**#1 U.S. Traffic Moat & AI Dealer Suite Fuel Durable QARSD Growth:** Serving 34,701 paying dealers (+3.1% YoY) and 36.9M U.S. monthly unique users, CarGurus expanded Q3'26 U.S. QARSD +7.3% YoY to $8,308 and International QARSD +14.3% YoY to $2,715. New AI pillars (StockVantage, PriceVantage, Guru) extend monetization beyond listings into dealer inventory software.", symbol="■", size=8.4)
    add_bullet_p(doc, "**Self-Funded Float Cannibalization Drives 20.9% GAAP EPS CAGR:** Having retired >30% of shares since Dec 2022 (~$931M repurchased FY23-9M'26) and authorizing a fresh $250.0M 2027 buyback program, CarGurus converts 9.7% Base 5Y revenue CAGR into 20.9% Continuing Ops GAAP EPS CAGR ($1.96 FY25A to $5.07 FY30E) while strictly expensing SBC.", symbol="■", size=8.4)

    # Figure 1 Stock Chart on Page 1 (compact 4.25in width so all 10 rows of Table 1 fit 100% cleanly on Page 1!)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(2); p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.25))

    # Page 1 Financial Summary Table (FY24A-FY28E)
    p1_cols = ["D", "E", "G", "H", "I"]
    p1_hdrs = ["Summary Financials ($M, ex-EPS)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["**Revenue (Continuing Ops)**"] + [fmt_m(is_s[f"{c}7"].value) for c in p1_cols],
        ["YoY Revenue Growth (%)"] + [fmt_pct(is_s[f"{c}8"].value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(is_s[f"{c}11"].value) for c in p1_cols],
        ["**GAAP Operating Income (EBIT)**"] + [fmt_m(is_s[f"{c}19"].value) for c in p1_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_pct(is_s[f"{c}20"].value) for c in p1_cols],
        ["**Non-GAAP Adj. EBITDA (Cont. Ops)**"] + [fmt_m(is_s[f"{c}42"].value) for c in p1_cols],
        ["Non-GAAP Adj. EBITDA Margin (%)"] + [fmt_pct(is_s[f"{c}43"].value) for c in p1_cols],
        ["**GAAP Diluted EPS — Cont. Ops ($)**"] + [fmt_m(is_s[f"{c}36"].value, 2) for c in p1_cols],
        ["Management Non-GAAP FCF ($M)"] + [fmt_m(cf_s[f"{c}35"].value) for c in p1_cols],
        ["EV / GAAP EBITDA (Post-SBC, at Spot)"] + [fmt_x(ev_cur / float(is_s[f"{c}40"].value)) for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        title="Table 1 — Financial Summary & Valuation Multiples (Base Case [ASSUMPTION])",
        source="FY2025 Form 10-K, Q3 2026 Form 10-Q, CARG Financial Model (2026-11-30). Continuing ops basis; SBC strictly expensed in GAAP EBIT/EPS.",
        highlight_rows={0, 5, 7}, font_size=7.7,
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "Table of Contents", level=1)
    toc_p = doc.add_paragraph()
    toc_r = toc_p.add_run()
    toc_r.font.name = "Calibri"; toc_r.font.size = Pt(9.5)
    add_field(toc_r, 'TOC \\o "1-3" \\h \\z \\u')
    add_body_p(doc, "Note: Field codes update automatically on LibreOffice PDF conversion or Microsoft Word 'Update Field'.", size=8.2)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "1. Investment Thesis & Risk/Reward Summary", level=1)
    add_body_p(
        doc,
        "We initiate coverage on **CarGurus, Inc. (NASDAQ: CARG)** with a **Buy** rating and a **12-Month Price Target of $44.00** "
        "($44.17 unrounded blended), offering **+33.2% upside** from the November 27, 2026 closing price of $33.04. Following a "
        "multi-year strategic distraction caused by its 2021 acquisition of CarOffer (digital wholesale), CarGurus completed the "
        "wind-down and accounting abandonment of CarOffer on December 31, 2025. Stripped of wholesale losses ($107.8M discontinued "
        "ops loss in FY2024; $40.8M in FY2025; $0.0M in 9M 2026), CarGurus has re-emerged as a pure-play, capital-light automotive "
        "marketplace crossing $1.01 billion in FY2026E revenue (+11.8% YoY) with 92%+ GAAP gross margins, mid-30% Non-GAAP Adjusted "
        "EBITDA margins, zero funded debt ($164.9M cash as of September 30, 2026), and one of the most aggressive self-funded share "
        "repurchase programs in mid-cap internet (>30% of shares retired since December 2022)."
    )
    add_sec_heading(doc, "Four Core Pillars of Our Bullish Thesis", level=2)
    add_bullet_p(doc, "**Pillar 1 — Pure-Play Margin Inflection Unmasked Post-CarOffer:** With CarOffer abandoned and FY2026 absorbing both a one-time $20.2M legacy Cambridge office lease impairment (121 First Street, Q1 2026) and stepped-up consumer brand investment (Guru AI assistant and Drake Maye national campaign), FY2027E represents a clean earnings inflection. We model GAAP EBIT margin expanding +390 bps from 24.2% (FY26E) to 28.1% (FY27E) and 32.6% by FY30E—even while strictly expensing ~$53M–$66M/yr of SBC and maintaining 14.5%–15.1% of revenue in AI/product R&D.")
    add_bullet_p(doc, "**Pillar 2 — Expanding Dealer Wallet Share via AI Predictive Software:** CarGurus is methodically converting its No. 1 U.S. consumer traffic moat (36.9M U.S. MAUs, 89.1M monthly sessions) into proprietary B2B dealer workflow software. Beyond core tiered Listings subscriptions, high-margin add-ons (Digital Deal, Audience Targeting, Highlight, Sell My Car) and the newly launched AI suite (PriceVantage, VINMax, and StockVantage launched November 2026) directly expand QARSD (+7.3% U.S. YoY to $8,308 in Q3 2026) and open Cox Automotive's entrenched vAuto inventory-software profit pool.")
    add_bullet_p(doc, "**Pillar 3 — International Monetization Flywheel (U.K. & Canada):** International revenue accelerated +28.8% YoY in 9M 2026 to $74.1M (9.8% of total revenue). Crucially, International QARSD ($2,715 in Q3 2026, +14.3% YoY) sits at less than one-third of U.S. QARSD ($8,308), creating a long, high-incrementality monetization runway across 8,299 International rooftops.")
    add_bullet_p(doc, "**Pillar 4 — Cannibal-Class Capital Return at a Compressed Multiple:** Trading at 10.8x LTM GAAP EV/EBITDA (8.4x FY26E Non-GAAP Adj. EBITDA) versus an 18.2x median for global pure-play vertical classifieds (AUTO.L, CAR.AX, G24.DE, CARS, ZG, CSGP), CarGurus generates $288M–$441M of annual management FCF across FY26E–FY30E. Deploying its newly authorized $250.0M 2027 buyback program at ~8%–9% FCF yields drives 20.9% 5Y GAAP Continuing Ops EPS CAGR ($1.96 FY25A to $5.07 FY30E) with zero financial leverage.")

    add_sec_heading(doc, "Balanced Counter-Thesis & Key Disconfirming Risks", level=2)
    add_body_p(
        doc,
        "Intellectual honesty requires acknowledging why CARG trades at a ~40% EV/EBITDA discount to global vertical peers. First, "
        "**Generative AI search disintermediation** (Google AI Overviews, Google Vehicle Ads, ChatGPT/Perplexity) threatens top-of-funnel "
        "organic car shopping—evidenced by Q3 2026 U.S. MAUs ticking down -3.4% YoY (36.9M vs. 38.2M in Q3 2025, though 9M 2026 U.S. MAUs "
        "rose +3.8% YoY to 37.1M) and prompting CarGurus to step up 9M 2026 Sales & Marketing by +16.2% YoY (+$41.1M). Second, **Amazon Autos** "
        "expanded across 130+ U.S. cities in April 2026 and is preparing a U.K. launch. Third, 30-day cancellable dealer subscriptions expose "
        "revenue if >11% auto loan APRs or tariff shocks compress dealership profitability. Fourth, Founder Langley Steinert holds 64.5% "
        "voting control via Class B shares (10 votes/share), eliminating hostile takeover optionality. Our $44.00 target explicitly embeds a "
        "34% EV/EBITDA discount to core global vertical peers (12.0x vs. 18.2x) and stresses a $28.76 Bear Case (-13.0% downside)."
    )
    add_chart(doc, "chart_33_scenario_implied_prices.png", "Figure 2 — Asymmetric Risk/Reward: Bear ($28.76), Base ($44.17), Bull ($56.02) & Prob.-Weighted ($43.46)", "CarGurus Financial Model (Valuation Summary & Scenarios Tabs).")

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Research Prose + Inline Charts)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "2. Company 101: Business Model, History, Management & Market", level=1)
    t1_text = RESEARCH_MD.read_text(encoding="utf-8")
    t1_secs = parse_md_sections(t1_text)

    sec_chart_map = [
        ("1. Company Overview", [("chart_07_consumer_traffic_engagement.png", "Figure 3 — Consumer Audience Scale: GA4 Monthly Unique Users & Sessions", "FY2025 10-K & Q3 2026 10-Q.")]),
        ("2. Company History", [("chart_08_caroffer_exit_inflection.png", "Figure 4 — CarOffer Exit Inflection: Continuing vs. Discontinued Ops Net Income", "FY2025 10-K Note 3 & Q3 2026 10-Q.")]),
        ("3. Management Team & Corporate Governance", [("chart_18_ownership_voting_structure.png", "Figure 5 — Dual-Class Share Structure: Economic Equity vs. Voting Power", "2026 DEF 14A & Q3 2026 10-Q.")]),
        ("4. Products & Services", []),
        ("5. Customers & Go-to-Market Strategy", [
            ("chart_05_paying_dealers_growth.png", "Figure 6 — Paying Dealer Rooftop Expansion (U.S. & International, FY23A–FY30E)", "FY2025 10-K, Q3 2026 10-Q & Revenue Model."),
            ("chart_06_qarsd_expansion.png", "Figure 7 — Quarterly Average Revenue per Subscribing Dealer (QARSD, FY23A–FY30E)", "FY2025 10-K, Q3 2026 10-Q & Revenue Model."),
        ]),
        ("6. Industry Overview", []),
        ("7. Competitive Landscape", []),
        ("8. Market Opportunity (TAM / SAM / SOM)", [("chart_16_tam_sam_som_opportunity.png", "Figure 8 — Market Opportunity Funnel: TAM ($19B), SAM ($7B) & CARG Penetration", "Marqstats (2026), Auto Trader FY26, Analyst Estimates [ASSUMPTION].")]),
        ("9. Risk Assessment", []),
    ]

    for sec_key, charts_after in sec_chart_map:
        if sec_key in t1_secs:
            add_sec_heading(doc, f"2.{sec_key}", level=2)
            render_md_lines(doc, t1_secs[sec_key])
            for c_fn, c_cap, c_src in charts_after:
                add_chart(doc, c_fn, c_cap, c_src)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "3. Financial Analysis, Operating Projections & Scenario Modeling", level=1)
    add_body_p(
        doc,
        "Our integrated 3-statement financial model (CARG_Financial_Model_2026-11-30.xlsx) anchors strictly on CarGurus's audited "
        "FY2023A–FY2025A continuing-operations recast (FY2025 Form 10-K, filed February 19, 2026) and Q3 2026 Form 10-Q (filed "
        "November 5, 2026) through September 30, 2026 (LTM Q3 2026A = $994.0M revenue), projecting five explicit fiscal years "
        "(FY2026E–FY2030E) under Bear, Base, and Bull scenarios controlled by a single workbook Case selector."
    )

    # Revenue Model Table & Charts (Core Priority Charts 03 & 04!)
    add_sec_heading(doc, "3.1 Revenue Disaggregation, KPI Drivers & Geographic Expansion", level=2)
    add_body_p(
        doc,
        "Following the CarOffer abandonment, CarGurus reports as a single operating segment disaggregated primarily by geography "
        "(U.S. vs. International) per ASC 280 / Note 14. In our Base Case [ASSUMPTION], FY2026E revenue of **$1,014.0M (+11.8% YoY)** "
        "aligns exactly with the midpoint of management's Q3 2026 full-year guidance ($1,011.5M–$1,016.5M), comprising $912.9M U.S. "
        "(+10.35% YoY) and $101.1M International (+26.85% YoY). Over FY2025A–FY2030E, consolidated revenue compounds at a **9.7% 5-year CAGR** "
        "to **$1,439.9M**, driven by disciplined U.S. rooftop expansion (+1.8%–2.5%/yr to 29,031 dealers), steady U.S. QARSD compounding "
        "toward ~$9,670 (+5.1% CAGR via StockVantage, PriceVantage, Digital Deal, and Audience Targeting upsell), and sustained double-digit "
        "International expansion (+14.0%–26.9%/yr to $218.7M, lifting International share from 8.8% in FY25A to 15.2% by FY30E)."
    )

    f_cols = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]
    f_hdrs = ["Revenue & KPIs ($M, ex-Dealers/QARSD)"] + [is_s[f"{c}6"].value for c in f_cols]
    rev_rows = [
        ["**U.S. Revenue ($M)**"] + [fmt_m(rev_s[f"{c}18"].value) for c in f_cols],
        ["U.S. YoY Growth (%)"] + [fmt_pct(rev_s[f"{c}19"].value) for c in f_cols],
        ["**International Revenue ($M)**"] + [fmt_m(rev_s[f"{c}20"].value) for c in f_cols],
        ["International YoY Growth (%)"] + [fmt_pct(rev_s[f"{c}21"].value) for c in f_cols],
        ["**Total Continuing Ops Revenue ($M)**"] + [fmt_m(rev_s[f"{c}22"].value) for c in f_cols],
        ["Total YoY Growth (%)"] + [fmt_pct(rev_s[f"{c}23"].value) for c in f_cols],
        ["U.S. Paying Dealers (EOP)"] + [f"{int(rev_s[f'{c}7'].value):,}" for c in f_cols],
        ["Intl. Paying Dealers (EOP)"] + [f"{int(rev_s[f'{c}9'].value):,}" for c in f_cols],
        ["**Total Paying Dealers (EOP)**"] + [f"{int(rev_s[f'{c}11'].value):,}" for c in f_cols],
        ["U.S. QARSD ($/Quarter)"] + [f"${float(rev_s[f'{c}12'].value):,.0f}" for c in f_cols],
        ["Intl. QARSD ($/Quarter)"] + [f"${float(rev_s[f'{c}13'].value):,.0f}" for c in f_cols],
        ["**Consolidated QARSD ($/Quarter)**"] + [f"${float(rev_s[f'{c}14'].value):,.0f}" for c in f_cols],
    ]
    add_styled_table(
        doc, f_hdrs, rev_rows,
        title="Table 2 — Revenue Model by Geography & Marketplace KPIs (FY2023A–FY2030E, Base Case)",
        source="CarGurus FY2025 10-K Note 14, Q3 2026 10-Q Note 13, & Revenue Model Tab [ASSUMPTION].",
        highlight_rows={4, 8, 11}, font_size=7.0,
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 9 — Continuing Operations Revenue & YoY Growth (FY2023A–FY2030E)", "FY2025 10-K, Q3 2026 10-Q & Base Case Model.")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 10 — Revenue by Monetization Stream (Stacked Area, FY2023A–FY2030E)", "Revenue Model Tab (Subscription vs. OEM/Financing split estimated [ASSUMPTION]).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 11 — Revenue by Geography: U.S. vs. International Mix Shift (FY2023A–FY2030E)", "FY2025 10-K Note 14, Q3 2026 10-Q Note 13 & Base Case Model.")

    # Margin Structure & Full Income Statement
    add_sec_heading(doc, "3.2 Margin Structure, OpEx Leverage & GAAP vs. Non-GAAP Reconciliation", level=2)
    add_body_p(
        doc,
        "CarGurus exhibits pure-software gross margins (92.8% in FY25A; 92.0% in 9M 2026), which we forecast at **92.1% in FY26E rising "
        "modestly to 92.5% by FY30E** [ASSUMPTION] as AI compute and cloud hosting scale against subscription revenue. Operating leverage is "
        "anchored in **Sales & Marketing**, which temporarily stepped up to 39.1% of revenue in 9M 2026 (+16.2% YoY) to support the Guru AI "
        "launch and Drake Maye brand campaign; we model S&M at 38.6% in FY26E tapering gradually to 34.5% by FY30E (-410 bps) as direct brand "
        "affinity and higher-retention dealer software mix reduce paid acquisition dependence. Simultaneously, we keep **Product, Technology & "
        "Development** elevated at 15.1% → 14.5% of revenue to fund ongoing AI innovation while G&A levers from 10.8% → 9.5%. Crucially, "
        "**Stock-Based Compensation ($52.7M in FY26E → $66.2M in FY30E, declining from 5.2% to 4.6% of revenue) is strictly expensed inside "
        "GAAP EBIT**, driving GAAP Operating Margin from 24.2% (FY26E, burdened by $19.7M Q1'26 lease impairment) to **28.1% (FY27E)** and "
        "**32.6% by FY30E**, corresponding to **40.3% Non-GAAP Adjusted EBITDA margin**—still well below U.K. peer Auto Trader (65.1%) and "
        "Australian peer CAR Group (45.8%)."
    )

    is_rows = [
        ["**Total Revenue**"] + [fmt_m(is_s[f"{c}7"].value) for c in f_cols],
        ["Cost of Revenue"] + [fmt_m(is_s[f"{c}9"].value) for c in f_cols],
        ["**Gross Profit**"] + [fmt_m(is_s[f"{c}10"].value) for c in f_cols],
        ["Gross Margin (%)"] + [fmt_pct(is_s[f"{c}11"].value) for c in f_cols],
        ["Sales & Marketing"] + [fmt_m(is_s[f"{c}13"].value) for c in f_cols],
        ["Product, Tech & Development"] + [fmt_m(is_s[f"{c}14"].value) for c in f_cols],
        ["General & Administrative"] + [fmt_m(is_s[f"{c}15"].value) for c in f_cols],
        ["Impairments & OpEx D&A"] + [fmt_m(float(is_s[f"{c}16"].value or 0) + float(is_s[f"{c}17"].value or 0)) for c in f_cols],
        ["**GAAP Operating Income (EBIT)**"] + [fmt_m(is_s[f"{c}19"].value) for c in f_cols],
        ["GAAP EBIT Margin (%)"] + [fmt_pct(is_s[f"{c}20"].value) for c in f_cols],
        ["Total Other Income, Net"] + [fmt_m(is_s[f"{c}23"].value) for c in f_cols],
        ["Provision for Income Taxes"] + [fmt_m(is_s[f"{c}25"].value) for c in f_cols],
        ["**Net Income — Continuing Ops**"] + [fmt_m(is_s[f"{c}27"].value) for c in f_cols],
        ["Discontinued Ops (CarOffer)"] + [fmt_m(is_s[f"{c}28"].value) for c in f_cols],
        ["**Net Income Attrib. to CARG**"] + [fmt_m(is_s[f"{c}31"].value) for c in f_cols],
        ["Diluted Shares (M)"] + [f"{float(is_s[f'{c}34'].value):.1f}" for c in f_cols],
        ["**GAAP Diluted EPS — Cont. Ops**"] + [fmt_m(is_s[f"{c}36"].value, 2) for c in f_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_m(is_s[f"{c}40"].value) for c in f_cols],
        ["Memo: Stock-Based Comp. (Cont.)"] + [fmt_m(is_s[f"{c}44"].value) for c in f_cols],
        ["**Non-GAAP Adjusted EBITDA**"] + [fmt_m(is_s[f"{c}42"].value) for c in f_cols],
        ["Non-GAAP Adj. EBITDA Margin (%)"] + [fmt_pct(is_s[f"{c}43"].value) for c in f_cols],
    ]
    add_styled_table(
        doc, f_hdrs, is_rows,
        title="Table 3 — Consolidated Income Statement & GAAP / Non-GAAP Bridge (FY2023A–FY2030E, Base Case)",
        source="FY2025 10-K, Q3 2026 10-Q, & Income Statement Tab [ASSUMPTION]. GAAP & Non-GAAP separated explicitly.",
        highlight_rows={0, 2, 8, 12, 16, 19}, font_size=6.8,
    )
    add_chart(doc, "chart_09_gross_margin_evolution.png", "Figure 12 — Gross Profit & Gross Margin Stability (FY2023A–FY2030E)", "Income Statement Tab.")
    add_chart(doc, "chart_10_opex_structure_leverage.png", "Figure 13 — Operating Expense Structure & Multi-Year Leverage (% of Revenue)", "Income Statement Tab.")
    add_chart(doc, "chart_11_ebit_and_adj_ebitda_margins.png", "Figure 14 — GAAP EBIT vs. GAAP EBITDA vs. Non-GAAP Adj. EBITDA Margin Trajectory", "Income Statement Tab (GAAP & Non-GAAP separated).")

    # Cash Flow, Capital Allocation & Buybacks
    add_sec_heading(doc, "3.3 Free Cash Flow Conversion, Capital Intensity & Share Cannibalization", level=2)
    add_body_p(
        doc,
        "Following the FY2024 build-out of CarGurus's 1001 Boylston Street Boston headquarters ($75.2M PP&E CapEx in FY24A), physical "
        "CapEx normalized sharply to $6.4M in FY25A and just $1.9M in 9M 2026. Including recurring Capitalized Website Development Costs "
        "($22.9M FY25A; modeled at 2.4% → 2.2% of revenue), total capital intensity sits below 3.0% of revenue. Consequently, management "
        "Non-GAAP Free Cash Flow expands from **$266.0M (FY25A, 29.3% margin)** to **$287.9M (FY26E)** and **$440.9M (FY30E, 30.6% margin)**, "
        "while **Economic Post-SBC Free Cash Flow** grows from **$215.5M (FY25A)** to **$374.7M (FY30E)**. Because CarGurus carries zero "
        "funded debt and maintains an undrawn $200.0M revolving credit facility through August 2031, excess cash is directed overwhelmingly "
        "to Class A share retirements ($250M FY26E, $225M–$275M/yr FY27E–FY30E in Base Case)—shrinking diluted shares from 114.2M (FY23A) "
        "and 92.0M (FY26E) down to ~69.2M by FY30E and driving **20.9% 5Y GAAP Continuing Ops EPS CAGR** while cash still builds to $574M."
    )
    add_chart(doc, "chart_12_free_cash_flow_and_sbc.png", "Figure 15 — Cash Flow Generation: CFO, Non-GAAP FCF & Post-SBC Economic FCF", "Cash Flow Statement Tab.")
    add_chart(doc, "chart_13_buyback_share_shrink.png", "Figure 16 — Share Cannibalization: Annual Buybacks ($M) vs. Diluted Shares (M)", "Cash Flow & Income Statement Tabs.")
    add_chart(doc, "chart_14_eps_compounding.png", "Figure 17 — Continuing Operations GAAP Diluted EPS Compounding (+20.9% 5Y CAGR)", "Income Statement Tab.")
    add_chart(doc, "chart_15_balance_sheet_net_cash.png", "Figure 18 — Zero-Debt Net Cash Balance Sheet & Equity Roll-Forward", "Balance Sheet Tab.")

    # Scenario Comparison
    add_sec_heading(doc, "3.4 Bear / Base / Bull Scenario Analysis", level=2)
    add_body_p(
        doc,
        "To stress-test AI search disruption, Amazon Autos competition, and dealer software adoption, we model three fully integrated "
        "scenarios toggled via Scenarios!Case (confirming exact 0.00 Balance Sheet balance checks across all three cases):"
    )
    sc_tbl_hdrs = ["Scenario Metric (FY2025A–FY2030E)", "Bear Case (Case = 1)", "Base Case (Case = 2)", "Bull Case (Case = 3)"]
    sc_tbl_rows = [
        ["Scenario Probability Weight [ASSUMPTION]", "20%", "60%", "20%"],
        ["5-Year Revenue CAGR (FY25A–FY30E)", "5.3%", "9.7%", "12.7%"],
        ["FY2030E Total Revenue ($M)", "$1,175.1", "$1,439.9", "$1,645.7"],
        ["FY2030E GAAP Gross Margin (%)", "89.8%", "92.5%", "93.5%"],
        ["FY2030E Sales & Marketing (% of Rev)", "40.8%", "34.5%", "31.5%"],
        ["**FY2030E GAAP Operating (EBIT) Margin (%)**", "**21.1%**", "**32.6%**", "**39.1%**"],
        ["FY2030E Non-GAAP Adj. EBITDA Margin (%)", "29.6%", "40.3%", "46.1%"],
        ["FY2030E GAAP Continuing Ops Diluted EPS ($)", "$2.41", "$5.07", "$7.47"],
        ["Terminal Growth Rate (g) / Exit EBITDA Multiple", "2.00% / 9.0x", "2.75% / 12.5x", "3.25% / 15.0x"],
        ["DCF Perpetuity Implied Price ($/sh)", "$23.55", "$42.79", "$59.15"],
        ["**Blended Scenario Price Target ($/sh)**", "**$28.76 (-13.0%)**", "**$44.17 (+33.7%)**", "**$56.02 (+69.5%)**"],
    ]
    add_styled_table(
        doc, sc_tbl_hdrs, sc_tbl_rows,
        title="Table 4 — Integrated Bear / Base / Bull Scenario Operating & Valuation Summary",
        source="CarGurus Financial Model (Scenarios, DCF & Valuation Summary Tabs; verified Case 1/2/3 runs).",
        highlight_rows={5, 10}, font_size=8.0,
    )
    add_chart(doc, "chart_17_bear_base_bull_revenue_ebit.png", "Figure 19 — Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories (FY26E–FY30E)", "Scenarios Tab.")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS (Full Task 3 Integration + Core Priority Charts 28 & 32!)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "4. Valuation Analysis & 12-Month Price Target", level=1)
    t3_text = VALUATION_MD.read_text(encoding="utf-8")
    t3_secs = parse_md_sections(t3_text)

    val_chart_map = [
        ("1. Executive Valuation Summary", [("chart_32_valuation_football_field.png", "Figure 20 — Valuation Football Field: CarGurus, Inc. ($33.04 Spot vs. $44.00 Target)", "Valuation Summary Tab (Core Priority Chart).")]),
        ("2. Discounted Cash Flow (DCF) Valuation", [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 21 — DCF 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g, $/Share)", "DCF Tab Live SUMPRODUCT Matrix (Core Priority Chart)."),
            ("chart_29_dcf_value_bridge_waterfall.png", "Figure 22 — DCF Enterprise-to-Equity Value Waterfall Bridge ($42.79/sh Base)", "DCF Tab."),
        ]),
        ("3. Comparable Company Analysis", [
            ("chart_30_comps_growth_vs_multiple.png", "Figure 23 — Peer Benchmarking Scatter: LTM EV/EBITDA vs. EBITDA Margin", "Comparable Companies Tab & Yahoo Finance (2026-11-27)."),
            ("chart_31_comps_valuation_multiples.png", "Figure 24 — Global Peer Multiples Benchmark: LTM EV/EBITDA & Forward P/E", "Comparable Companies Tab & Yahoo Finance (2026-11-27)."),
        ]),
        ("4. Scenario Analysis & Probability-Weighted Expected Value", []),
        ("5. Key Catalysts & Valuation Risks", []),
    ]
    for sec_key, charts_after in val_chart_map:
        if sec_key in t3_secs:
            add_sec_heading(doc, f"4.{sec_key}", level=2)
            render_md_lines(doc, t3_secs[sec_key])
            for c_fn, c_cap, c_src in charts_after:
                add_chart(doc, c_fn, c_cap, c_src)

    # =========================================================================
    # APPENDIX A: EXTENDED FINANCIAL MODEL TABLES (Balance Sheet & Cash Flows)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "Appendix A: Extended Financial Statements (Balance Sheet & Cash Flows)", level=1)

    bs_rows = [
        ["**Cash & Cash Equivalents**"] + [fmt_m(bs_s[f"{c}8"].value) for c in f_cols],
        ["Short-Term Investments"] + [fmt_m(bs_s[f"{c}9"].value) for c in f_cols],
        ["Accounts Receivable, Net"] + [fmt_m(bs_s[f"{c}10"].value) for c in f_cols],
        ["Prepaids, Def. Contract & Other Curr."] + [fmt_m(float(bs_s[f"{c}11"].value or 0) + float(bs_s[f"{c}12"].value or 0)) for c in f_cols],
        ["**Total Current Assets**"] + [fmt_m(bs_s[f"{c}13"].value) for c in f_cols],
        ["Property & Equipment, Net (incl. Web)"] + [fmt_m(bs_s[f"{c}15"].value) for c in f_cols],
        ["Goodwill & Intangible Assets, Net"] + [fmt_m(float(bs_s[f"{c}16"].value or 0) + float(bs_s[f"{c}17"].value or 0)) for c in f_cols],
        ["Operating Lease ROU Assets"] + [fmt_m(bs_s[f"{c}18"].value) for c in f_cols],
        ["Deferred Tax & Other NC Assets"] + [fmt_m(float(bs_s[f"{c}19"].value or 0) + float(bs_s[f"{c}20"].value or 0)) for c in f_cols],
        ["**Total Assets**"] + [fmt_m(bs_s[f"{c}22"].value) for c in f_cols],
        ["Accounts Payable & Accrued Liab."] + [fmt_m(float(bs_s[f"{c}26"].value or 0) + float(bs_s[f"{c}27"].value or 0)) for c in f_cols],
        ["Deferred Revenue"] + [fmt_m(bs_s[f"{c}28"].value) for c in f_cols],
        ["Operating Lease Liab. (Curr. + NC)"] + [fmt_m(float(bs_s[f"{c}29"].value or 0) + float(bs_s[f"{c}34"].value or 0)) for c in f_cols],
        ["Total Funded Debt (ST + LT)"] + [fmt_m(bs_s[f"{c}49"].value) for c in f_cols],
        ["Other Non-Current Liabilities"] + [fmt_m(bs_s[f"{c}35"].value) for c in f_cols],
        ["**Total Liabilities**"] + [fmt_m(bs_s[f"{c}37"].value) for c in f_cols],
        ["**Total Stockholders' Equity**"] + [fmt_m(bs_s[f"{c}44"].value) for c in f_cols],
        ["**Balance Check (Assets - L&E)**"] + [fmt_m(bs_s[f"{c}47"].value, 2) for c in f_cols],
    ]
    add_styled_table(
        doc, f_hdrs, bs_rows,
        title="Table A1 — Consolidated Balance Sheet Summary (FY2023A–FY2030E, USD Millions)",
        source="FY2025 10-K, Q3 2026 10-Q (LTM col = Sep 30, 2026), & Balance Sheet Tab [ASSUMPTION].",
        highlight_rows={4, 9, 15, 16, 17}, font_size=6.8,
    )

    cf_rows = [
        ["Consolidated Net Income"] + [fmt_m(cf_s[f"{c}7"].value) for c in f_cols],
        ["Depreciation & Amortization"] + [fmt_m(cf_s[f"{c}8"].value) for c in f_cols],
        ["Stock-Based Compensation"] + [fmt_m(cf_s[f"{c}9"].value) for c in f_cols],
        ["Non-Cash Impairments"] + [fmt_m(cf_s[f"{c}10"].value) for c in f_cols],
        ["Deferred Taxes, WC & Other Op."] + [fmt_m(sum(float(cf_s[f"{c}{r}"].value or 0) for r in range(11, 16))) for c in f_cols],
        ["**Cash Flow from Operations (CFO)**"] + [fmt_m(cf_s[f"{c}16"].value) for c in f_cols],
        ["Purchases of PP&E (CapEx)"] + [fmt_m(cf_s[f"{c}19"].value) for c in f_cols],
        ["Capitalized Website Dev. Costs"] + [fmt_m(cf_s[f"{c}20"].value) for c in f_cols],
        ["ST Investments & Other Investing"] + [fmt_m(cf_s[f"{c}21"].value) for c in f_cols],
        ["**Cash Flow from Investing (CFI)**"] + [fmt_m(cf_s[f"{c}22"].value) for c in f_cols],
        ["Repurchases of Common Stock"] + [fmt_m(cf_s[f"{c}24"].value) for c in f_cols],
        ["RSU Tax Withholding & Other Fin."] + [fmt_m(float(cf_s[f"{c}25"].value or 0) + float(cf_s[f"{c}26"].value or 0)) for c in f_cols],
        ["**Cash Flow from Financing (CFF)**"] + [fmt_m(cf_s[f"{c}27"].value) for c in f_cols],
        ["Ending Cash & Restricted Cash"] + [fmt_m(cf_s[f"{c}32"].value) for c in f_cols],
        ["**Non-GAAP Free Cash Flow**"] + [fmt_m(cf_s[f"{c}35"].value) for c in f_cols],
        ["**Economic Post-SBC FCF**"] + [fmt_m(cf_s[f"{c}37"].value) for c in f_cols],
    ]
    add_styled_table(
        doc, f_hdrs, cf_rows,
        title="Table A2 — Consolidated Cash Flow Statement & Free Cash Flow Summary (FY2023A–FY2030E, USD Millions)",
        source="FY2025 10-K, Q3 2026 10-Q, & Cash Flow Statement Tab [ASSUMPTION].",
        highlight_rows={5, 9, 12, 14, 15}, font_size=6.8,
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (Clickable Hyperlinks)
    # =========================================================================
    add_sec_heading(doc, "Appendix B: Data Sources & Primary References", level=1)
    refs = [
        ("CarGurus Q3 2026 Form 10-Q (Period Ended Sep 30, 2026; filed Nov 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1494259/000119312526449875/carg-20260930.htm"),
        ("CarGurus Q3 2026 Earnings Release (Form 8-K Ex. 99.1; filed Nov 5, 2026)", "https://www.sec.gov/Archives/edgar/data/1494259/000119312526449825/carg-ex99_1.htm"),
        ("CarGurus CFO Appointment Form 8-K (Matthew Mandel; filed Sep 3, 2026)", "https://www.sec.gov/Archives/edgar/data/1494259/000119312526381142/d43018d8k.htm"),
        ("CarGurus 2026 Definitive Proxy Statement (DEF 14A; filed Apr 22, 2026)", "https://www.sec.gov/Archives/edgar/data/1494259/000119312526170400/carg-20260422.htm"),
        ("CarGurus FY2025 Form 10-K (Period Ended Dec 31, 2025; filed Feb 19, 2026)", "https://www.sec.gov/Archives/edgar/data/1494259/000119312526059435/carg-20251231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001494259; accessed Nov 30, 2026)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001494259.json"),
        ("Yahoo Finance Market Data & Peer Comps (Market Anchor: Nov 27, 2026)", "https://finance.yahoo.com/quote/CARG"),
        ("Auto Trader Group plc FY2026 Results (Year Ended Mar 31, 2026)", "https://www.londonstockexchange.com/en/news/article/AUTO/full-year-results-for-the-year-ended-31-march-2026/17601884"),
        ("Business Wire — Copart Completes $1.9B Acquisition of ACV Auctions (Oct 16, 2026)", "https://www.businesswire.com/news/home/20261015338070/en/Copart-Completes-Acquisition-of-ACV"),
        ("Auto Remarketing — CarGurus StockVantage AI Inventory Launch (Nov 10, 2026)", "https://www.autoremarketing.com/ar/technology/cargurus-shifts-from-listings-to-ai-agent-playing-larger-role-in-consumer-journey-dealer-workflow/"),
        ("Car Dealer Magazine — Amazon Autos U.K. Preparation (Nov 27, 2026)", "https://cardealermagazine.co.uk/car-retail-rivals-fire-warning-to-amazon-as-retail-giant-prepares-uk-autos-launch/329134"),
        ("Marqstats — U.S. Used Car Market Report ($870B Market & Tariffs, Nov 14, 2026)", "https://marqstats.com/reports/united-states-used-car-market/"),
    ]
    for idx, (label, url) in enumerate(refs, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(2.5)
        r_n = p.add_run(f"{idx}. {label} — ")
        r_n.font.name = "Calibri"; r_n.font.size = Pt(8.8); r_n.font.color.rgb = DARK_RGB
        add_hyperlink(p, url, url)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_sec_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_body_p(
        doc,
        "**DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY:** This document is a preliminary institutional research draft prepared "
        "exclusively for internal supervisory and analyst review. It is NOT authorized for external publication, client distribution, "
        "or solicitation of any transaction in any security.",
        size=8.6,
    )
    add_body_p(
        doc,
        "**NOT INVESTMENT ADVICE:** Nothing in this report constitutes personalized investment advice, legal or tax advice, or an offer "
        "or recommendation to buy, sell, or hold securities of CarGurus, Inc. (NASDAQ: CARG) or any peer company mentioned herein. "
        "All forward-looking financial projections, WACC parameters, terminal growth assumptions, and target multiples are explicit "
        "analyst estimates tagged [ASSUMPTION] and are subject to substantial forecasting risk. Unverified or undisclosed operating "
        "metrics (e.g., dealer cohort NDR/LTV-CAC) are explicitly marked [UNSOURCED] and excluded from valuation models.",
        size=8.6,
    )
    add_body_p(
        doc,
        "**RATING SCALE DEFINITION:** Buy (>= +15.0% implied 12-month total return); Hold (-10.0% to +15.0% implied 12-month total return); "
        "Sell (<= -10.0% implied 12-month total return). GAAP and Non-GAAP financial metrics are separated and reconciled throughout; "
        "Stock-Based Compensation is strictly treated as a real economic operating expense in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        size=8.6,
    )
    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Prepared For Review By", "Supervisory Review Status", "Draft Date"]):
        c = sign_tbl.cell(0, j); set_cell_shading(c, SUBHDR_HEX); set_cell_margins(c, top=35, bottom=35, left=60, right=60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5)
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "November 30, 2026"]):
        c = sign_tbl.cell(1, j); set_cell_margins(c, top=40, bottom=40, left=60, right=60)
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v); r.font.name = "Calibri"; r.font.size = Pt(8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
