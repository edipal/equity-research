#!/usr/bin/env python3
"""
Programmatic Task 5 Assembly Script for JSC Kaspi.kz (NASDAQ: KSPI) Initiating Coverage Report.
Generates: research/companies/KSPI/reports/KSPI_Initiation_Report_2026-11-30.docx

Integrates:
  - Page 1 Institutional INITIATING COVERAGE Tearsheet (written with final reconciled figures)
  - Page 2 Table of Contents (Word TOC field + section roadmap)
  - Investment Thesis & Balanced Risks
  - Company 101 (reusing Task 1 prose cleanly converted to native Word styles — zero raw markdown tokens!)
  - Financial Analysis, Projections & Bear/Base/Bull Scenarios (tables extracted directly from Excel data_only=True)
  - Valuation Analysis (Ke_USD build, Equity Excess-Capital DCF, 5x5 Ke x g & FX Stress matrices, SOTP, 9-Peer Comps, Football Field)
  - All 22 Task 4 300-DPI PNG charts embedded inline at <= 6.0 inches width
  - Mandatory Appendices A (Extended Model Tables), B (Data Sources with clickable hyperlinks), & C (Disclosures & Important Disclaimers)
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

REPO = Path("/home/antigravity/edipal/equity-research")
KSPI_DIR = REPO / "research/companies/KSPI"
DATA_DIR = KSPI_DIR / "data"
MODEL_XLSX = KSPI_DIR / "models/KSPI_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = KSPI_DIR / "reports/KSPI_Research_Document_2026-11-30.md"
VALUATION_MD = KSPI_DIR / "reports/KSPI_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = KSPI_DIR / "reports/charts"
OUT_DOCX = KSPI_DIR / "reports/KSPI_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
ACCENT_HEX = "BDD7EE"
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
GREEN_RGB = RGBColor(0x00, 0x6B, 0x3C)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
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


def add_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri")
    rFonts.set(qn("w:hAnsi"), "Calibri")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.extend([rFonts, sz, color, u])
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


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


def add_styled_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse inline **bold**, *italic*, and `code` cleanly into Word runs — zero raw markdown tokens left!"""
    # Strip any remaining lone backticks cleanly
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2].replace("`", "")
            r = p.add_run(inner)
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            inner = tok[1:-1].replace("`", "")
            r = p.add_run(inner)
            r.italic = True
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        else:
            inner = tok[1:-1]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        tail = text[pos:].replace("**", "").replace("`", "")
        r = p.add_run(tail)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_bar(doc: Document, title: str, level: int = 1):
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = NAVY_RGB
        run.font.size = Pt(13 if level == 1 else (11 if level == 2 else 10))
        run.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
    return p


def add_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5, italic: bool = False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if italic:
        r = p.add_run(text.replace("**", "").replace("`", ""))
        r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(size)
        r.font.color.rgb = MUTED_RGB
    else:
        add_styled_runs(p, text, base_size=size)
    return p


def add_bullet(doc: Document, text: str, symbol: str = "■ ", size: float = 9.3, space_after: float = 3.5):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.15)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.color.rgb = NAVY_RGB
    rs.bold = True
    add_styled_runs(p, text, base_size=size)
    return p


def add_chart(doc: Document, fname: str, caption: str, source: str, width_in: float = 5.9):
    img_path = CHARTS_DIR / fname
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing required chart: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(caption)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(1.5)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(6)
    sr = src_p.add_run(f"Source: {source}")
    sr.italic = True
    sr.font.name = "Calibri"
    sr.font.size = Pt(8.0)
    sr.font.color.rgb = MUTED_RGB


def add_data_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    title: str | None = None,
    source: str | None = None,
    highlight_rows: set[int] | None = None,
    bold_rows: set[int] | None = None,
    font_size: float = 8.2,
    col_widths: list[float] | None = None,
    pad_v: int = 40,
):
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.bold = True
        tr.font.name = "Calibri"
        tr.font.size = Pt(9.5)
        tr.font.color.rgb = NAVY_RGB

    highlight_rows = highlight_rows or set()
    bold_rows = bold_rows or set()

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=pad_v + 12, bottom=pad_v + 12, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if col_widths and j < len(col_widths):
            cell.width = Inches(col_widths[j])

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        rPr = row._tr.get_or_add_trPr()
        rPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hi = i in highlight_rows
        is_b = is_hi or (i in bold_rows)
        bg = ACCENT_HEX if is_hi else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=pad_v, bottom=pad_v, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.bold = is_b
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB
            if col_widths and j < len(col_widths):
                cell.width = Inches(col_widths[j])

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True
        sr.font.name = "Calibri"
        sr.font.size = Pt(8.0)
        sr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_text: str) -> dict[str, list[str]]:
    """Split markdown into level-2 (`## `) sections for clean verbatim conversion to DOCX."""
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for ln in md_text.splitlines():
        if ln.startswith("## "):
            cur = ln[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str]):
    """Convert markdown lines (### subheadings, bullets, numbered items, prose) cleanly to native Word elements."""
    for ln in lines:
        s = ln.strip()
        if not s or s == "---":
            continue
        if s.startswith("### "):
            add_section_bar(doc, s[4:].strip(), level=2)
        elif s.startswith("- "):
            add_bullet(doc, s[2:].strip(), symbol="• ", size=9.3, space_after=3.0)
        elif re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^\d+\.\s+", "", s)
            num = s.split(".", 1)[0]
            add_bullet(doc, txt, symbol=f"{num}. ", size=9.3, space_after=3.2)
        else:
            add_para(doc, s, space_after=4.5, size=9.5)


def fmt_kzt(v) -> str:
    if v is None or isinstance(v, str):
        return "-"
    return f"{v:,.0f}" if v >= 0 else f"({abs(v):,.0f})"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return "-"
    return f"{v*100:.1f}%"


def fmt_usd(v) -> str:
    if v is None or isinstance(v, str):
        return "-"
    return f"${v:,.2f}" if v >= 0 else f"(${abs(v):,.2f})"


def fmt_usdm(v) -> str:
    if v is None or isinstance(v, str):
        return "-"
    return f"${v:,.0f}" if v >= 0 else f"(${abs(v):,.0f})"


def main():
    wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_sotp = wb["SOTP"]
    ws_cc = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    S = json.loads((DATA_DIR / "model_summary.json").read_text())
    research_secs = parse_md_sections(RESEARCH_MD.read_text(encoding="utf-8"))

    doc = Document()

    # Configure margins (0.70" L/R -> 7.1" usable width; keep all charts <= 5.95")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)
        sec.different_first_page_header_footer = False

        # Running header
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | JSC Kaspi.kz (NASDAQ: KSPI) — Initiating Coverage | 2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.8)
        hr.font.color.rgb = MUTED_RGB

        # Running footer with Page X of Y
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.8)
        fr1.font.color.rgb = MUTED_RGB
        add_field(ftr.add_run(), "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(7.8)
        fr2.font.color.rgb = MUTED_RGB
        add_field(ftr.add_run(), "NUMPAGES")
        for r in ftr.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.font.color.rgb = MUTED_RGB

    # Default Normal style
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)
    normal.font.color.rgb = DARK_RGB

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE INSTITUTIONAL TEARSHEET
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner_tbl.autofit = False
    c_draft = banner_tbl.rows[0].cells[0]
    c_draft.width = Inches(7.1)
    set_cell_shading(c_draft, "B00000")
    set_cell_margins(c_draft, top=22, bottom=22, left=80, right=80)
    p0 = c_draft.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(0)
    r0 = p0.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r0.bold = True
    r0.font.name = "Calibri"
    r0.font.size = Pt(8.2)
    r0.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    c_hdr = banner_tbl.rows[1].cells[0]
    c_hdr.width = Inches(7.1)
    set_cell_shading(c_hdr, NAVY_HEX)
    set_cell_margins(c_hdr, top=50, bottom=50, left=100, right=100)
    p1 = c_hdr.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(1)
    r1 = p1.add_run("INITIATING COVERAGE  |  JOINT STOCK COMPANY KASPI.KZ (NASDAQ: KSPI)")
    r1.bold = True
    r1.font.name = "Calibri"
    r1.font.size = Pt(13.8)
    r1.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p1b = c_hdr.add_paragraph()
    p1b.paragraph_format.space_before = Pt(0)
    p1b.paragraph_format.space_after = Pt(0)
    r1b = p1b.add_run("EM SuperApp & Digital Financial Services  |  Kazakhstan & Türkiye  |  Report Date: 2026-11-30  |  Market Anchor: 2026-11-27")
    r1b.font.name = "Calibri"
    r1b.font.size = Pt(8.4)
    r1b.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Top 2-column layout: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(1)
    sp.paragraph_format.space_after = Pt(1)

    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_tbl.autofit = False
    left_c, right_c = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    left_c.width = Inches(2.60)
    right_c.width = Inches(4.50)
    set_cell_shading(left_c, GREY_HEX)
    set_cell_margins(left_c, top=35, bottom=35, left=75, right=65)
    set_cell_margins(right_c, top=15, bottom=15, left=55, right=10)

    # Rating box inside left cell
    rating_lines = [
        ("Rating:", f"{S['rating'].upper()}", GREEN_RGB, True, 10.5),
        ("Price (2026-11-27):", f"${S['spot_price']:.2f}", DARK_RGB, True, 9.0),
        ("12M Price Target:", f"${S['target_rounded']:.2f} (+{S['implied_return_pct']:.1f}%)", NAVY_RGB, True, 9.5),
        ("Cash Div Yield (Ann.):", f"{S['div_yield_pct']:.1f}% (Total +{S['total_return_pct']:.1f}%)", GREEN_RGB, True, 8.3),
        ("52-Week Range:", "$68.59 – $109.94", DARK_RGB, False, 8.2),
        ("Market Cap (Diluted):", f"${S['market_cap_usd_m']/1000:.2f}B ({S['diluted_shares_m']:.2f}M ADS)", DARK_RGB, False, 8.2),
        ("Spot FX (KZT / USD):", f"{S['fx_spot']:.2f} (TRY 50.77)", DARK_RGB, False, 8.2),
        ("WACC / Cost of Equity:", "13.29% (g_USD = 3.00%)", DARK_RGB, False, 8.2),
        ("LTM / FY27E P/E:", f"{S['kspi_ltm_pe']:.1f}x / {S['kspi_fwd_pe']:.1f}x | ROE {S['kspi_roe']:.1f}%", DARK_RGB, False, 8.2),
        ("Bear / Bull Targets:", "$86.00 / $223.00", DARK_RGB, False, 8.2),
    ]
    for idx, (k, v, clr, bld, sz) in enumerate(rating_lines):
        pl = left_c.paragraphs[0] if idx == 0 else left_c.add_paragraph()
        pl.paragraph_format.space_before = Pt(0)
        pl.paragraph_format.space_after = Pt(0.8)
        rk = pl.add_run(f"{k} ")
        rk.font.name = "Calibri"
        rk.font.size = Pt(8.0)
        rk.font.color.rgb = MUTED_RGB
        rk.bold = True
        rv = pl.add_run(v)
        rv.font.name = "Calibri"
        rv.font.size = Pt(sz)
        rv.font.color.rgb = clr
        rv.bold = bld

    p_an = left_c.add_paragraph()
    p_an.paragraph_format.space_before = Pt(3)
    p_an.paragraph_format.space_after = Pt(0)
    ra = p_an.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]\nDate: 2026-11-30 | Status: DRAFT")
    ra.font.name = "Calibri"
    ra.font.size = Pt(7.3)
    ra.font.color.rgb = MUTED_RGB

    # Right cell: Figure 1 Stock Chart
    pr_cap = right_c.paragraphs[0]
    pr_cap.paragraph_format.space_before = Pt(0)
    pr_cap.paragraph_format.space_after = Pt(1)
    r_rc = pr_cap.add_run("Figure 1 - KSPI Indexed Performance vs. S&P 500, MELI & NU")
    r_rc.bold = True
    r_rc.font.name = "Calibri"
    r_rc.font.size = Pt(8.2)
    r_rc.font.color.rgb = NAVY_RGB
    pr_img = right_c.add_paragraph()
    pr_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr_img.paragraph_format.space_before = Pt(0)
    pr_img.paragraph_format.space_after = Pt(1)
    pr_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.95))
    pr_src = right_c.add_paragraph()
    pr_src.paragraph_format.space_before = Pt(0)
    pr_src.paragraph_format.space_after = Pt(0)
    rs1 = pr_src.add_run("Source: yfinance daily close through 2026-11-27 (NASDAQ IPO = 100).")
    rs1.italic = True
    rs1.font.name = "Calibri"
    rs1.font.size = Pt(7.0)
    rs1.font.color.rgb = MUTED_RGB

    # Headline Thesis Bar on Page 1
    p_bar = doc.add_paragraph()
    p_bar.paragraph_format.space_before = Pt(3.5)
    p_bar.paragraph_format.space_after = Pt(2)
    rb = p_bar.add_run("INITIATING COVERAGE — BUY ($149 TARGET) | 41% ROE SUPERAPP PRICED AT 7x P/E AS 2027 RATE & TÜRKIYE INFLECTION BEGINS")
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.2)
    rb.font.color.rgb = NAVY_RGB

    # 4 Quantified Page 1 Bullets
    p1_bullets = [
        "**Initiating Coverage with a Buy Rating and $149.00 12-Month Target (+64.6% Price Upside; +74.6% Total Return with 10.0% Cash Yield).** At $90.53 per ADS, JSC Kaspi.kz trades at just 7.1x LTM P/E and 5.9x FY2027E P/E—valuing Central Asia's dominant SuperApp (77 monthly transactions/active consumer, 68% DAU/MAU, 41.4% LTM ROE) like a stagnant frontier bank rather than a 70%-tech-earnings platform. Our $149.00 target blends Equity-Level Excess-Capital DCF ($154.77, 50% weight at WACC / Ke_USD = 13.29% and -4.5%/yr KZT depreciation), SOTP ($146.20, 30%), and Peer Multiples ($139.08 at 9.0x FY27E P/E, 20%) [ASSUMPTION].",
        "**Peak 2026 Regulatory & Funding Headwinds Now Turning into a 2027 Earnings Tailwind (+21% YoY NI Re-Acceleration).** FY2026 absorbed Kazakhstan's 25% bank CIT hike, NBRK's 5% KZT / 15% FX minimum reserve requirements, and peak 14.9% deposit funding costs, flattening 9M 2026 net income (+0.1% YoY to KZT 791.8B). With Kazakhstan CPI easing to 9.3%, the NBRK cutting rates 225 bps to 15.75%, and Kaspi cutting 3-month deposit rates by 200 bps in Aug–Oct 2026, we model attributable net income re-accelerating +21.0% YoY in FY2027E to KZT 1,357.9B ($15.45 diluted EPS) [ASSUMPTION].",
        "**New Domestic Growth Engines (Magnum Daily & Kasper AI) Plus Disciplined Türkiye Optionality (93.5% Hepsiburada + Hepsi Bank).** Kazakhstan Payments and Marketplace alone justify $115.37/ADS in our SOTP (>127% of spot price), propelled by 42%–73% VAS growth (16.3% e-Com 3P take rate), Kasper AI (1.4M users, 2.0x order GMV), and franchised Magnum Daily convenience stores (~15% store EBITDA margin, scaling from 42 to 300 stores by YE2027). In Türkiye, Kaspi lifted its Hepsiburada stake to 93.51%, closed Rabobank A.Ş. (Hepsi Bank) in July 2026, and launched Hepsicredit (~8% of Oct smartphone GMV); our SOTP carries Türkiye conservatively at $1.37B ($7.18/ADS).",
        "**Key Risks Balanced by Fortress Capital (21.1% Basel III Tier 1) & 10% Cash Yield.** Primary risks include KZT/TRY FX volatility, consumer NPL drift (6.9% at Q3 2026; 74% coverage), Türkiye execution vs. Trendyol, Kazakh regulatory/tax extraction, and Baring Funds secondary overhang (18.23% stake). Even under extreme FX stress (-9.0%/yr KZT devaluation at 14.29% Ke), intrinsic value holds at $122.93/ADS (+36%), while KZT 4,000/yr annualized dividends pay investors ~10% cash yield to wait.",
    ]
    for b in p1_bullets:
        pb = add_bullet(doc, b, symbol="■ ", size=8.0, space_after=1.8)
        pb.paragraph_format.line_spacing = 1.05

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A–FY27E)
    p1_cols = ["C", "D", "E", "H", "I"]
    p1_hdrs = ["Financial & Valuation Summary (IFRS, KZT Billions)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    p1_rows = [
        ["Consolidated Revenue (KZT Billions)"] + [f"{ws_is[f'{c}11'].value/1000:,.1f}" for c in p1_cols],
        ["Revenue YoY Growth (%)"] + ["-", fmt_pct(ws_is["D12"].value), fmt_pct(ws_is["E12"].value), fmt_pct(ws_is["H12"].value), fmt_pct(ws_is["I12"].value)],
        ["Adjusted EBITDA (Non-IFRS, KZT Billions)"] + [f"{ws_is[f'{c}43'].value/1000:,.1f}" for c in p1_cols],
        ["Net Income Attributable (KZT Billions)"] + [f"{ws_is[f'{c}29'].value/1000:,.1f}" for c in p1_cols],
        ["Diluted EPS (KZT / Share)"] + [f"{ws_is[f'{c}35'].value:,.0f}" for c in p1_cols],
        ["Diluted EPS (USD / ADS, Period-End FX)"] + [fmt_usd(ws_is[f"{c}36"].value) for c in p1_cols],
        ["Return on Average Equity (ROE %)"] + [fmt_pct(ws_bs[f"{c}42"].value) for c in p1_cols],
        ["Period-End FX (KZT / USD)"] + [f"{ws_rev[f'{c}49'].value:.2f}" for c in p1_cols],
        ["Implied P/E at $90.53 (x)"] + [f"{S['spot_price']/ws_is[f'{c}36'].value:.1f}x" for c in p1_cols],
    ]
    add_data_table(
        doc, p1_hdrs, p1_rows,
        source="KSPI FY2025 Form 20-F (filed 2026-03-16), 9M 2026 Form 6-K (filed 2026-11-12), internal draft model [ASSUMPTION]. IFRS primary except Non-IFRS Adj. EBITDA.",
        bold_rows={0, 3, 5, 8}, font_size=7.4, col_widths=[2.85, 0.85, 0.85, 0.85, 0.85, 0.85], pad_v=18
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "TABLE OF CONTENTS", level=1)
    p_toc = doc.add_paragraph()
    add_field(p_toc.add_run(), 'TOC \\o "1-2" \\h \\z \\u')
    add_para(doc, "Note: Table of Contents page numbers automatically update upon LibreOffice / Microsoft Word field refresh.", italic=True, size=8.5)
    toc_roadmap = [
        ["1. Initiating Coverage Summary (Tearsheet)", "Page 1"],
        ["2. Investment Thesis & Balanced Risk Framework", "Section 2"],
        ["3. Company Overview, History & Management (Company 101)", "Section 3"],
        ["4. Products, Customers, Industry & Competitive Landscape", "Section 4"],
        ["5. Financial Analysis, Projection Assumptions & Bear/Base/Bull Scenarios", "Section 5"],
        ["6. Valuation Analysis (Ke_USD, Equity Excess-Capital DCF, SOTP & Comps)", "Section 6"],
        ["Appendix A: Extended Integrated 3-Statement Model Tables", "Appendix A"],
        ["Appendix B: Primary Data Sources & Hyperlinked References", "Appendix B"],
        ["Appendix C: Mandatory Disclosures, Integrity Notice & Sign-Off", "Appendix C"],
    ]
    add_data_table(doc, ["Report Section", "Reference"], toc_roadmap, font_size=8.8, col_widths=[5.6, 1.5])

    # =========================================================================
    # SECTION 2: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "2. INVESTMENT THESIS & BALANCED RISK ASSESSMENT", level=1)
    add_section_bar(doc, "2.1 Four Core Pillars of the Investment Case", level=2)
    thesis_pillars = [
        "**Pillar 1 — Macro & Funding-Cost Inflection Driving +21% YoY FY2027E Net Income Growth:** During 2025–2026, Kazakhstan's inflation spike pushed the NBRK base rate to 18.00%, lifting Kaspi's deposit funding cost by +150 bps YoY to 14.9% in Q3 2026, while Kazakhstan simultaneously implemented a 25% banking corporate income tax (up from 20%) and raised non-interest-bearing NBRK minimum reserve requirements to 5.0% KZT / 15.0% FX. These non-recurring regulatory resets masked Kaspi's underlying volume health and compressed valuation to 7.1x LTM P/E. By October 2026, twelve consecutive months of disinflation (CPI down to 9.3%) enabled four NBRK rate cuts down to 15.75%, and Kaspi lowered its 3-month deposit rate by 200 bps across August and October 2026. Because Kaspi's asset duration averages just 9.1 months while deposit liabilities reprice rapidly, we project Fintech net interest spreads to widen meaningfully across FY2027E–FY2028E, propelling consolidated attributable net income from KZT 1,122.1B in FY2026E to KZT 1,357.9B (+21.0% YoY) in FY2027E and KZT 2,084.3B by FY2030E [ASSUMPTION].",
        "**Pillar 2 — Unmatched Closed-Loop SuperApp Economics & Next-Wave Domestic Engines (Magnum Daily & Kasper AI):** With 15.7M MAU, 68% DAU/MAU, 77 monthly transactions per active consumer, 764K merchants, and 10,441 Kaspi Postomats handling 58% of e-Commerce deliveries, Kaspi possesses a self-reinforcing moat that keeps customer acquisition marketing below ~2% of Kazakhstan revenue. High-margin Value-Added Services (Kaspi Advertising + Delivery) grew 42%–73% YoY in 2026, lifting e-Commerce 3P take rate by +210 bps YoY to 16.3% in Q3 2026. Two new domestic vectors extend the runway further: (i) **Kasper**, Kaspi's bilingual AI shopping assistant launched in July 2026, already reaches 1.4M users with 1.5x conversion and 2.0x average order GMV vs. text search; and (ii) **Magnum Daily** franchised convenience stores (~15% store-level EBITDA margin, 18-month payback across the 42-store Almaty pilot) target a $9B Kazakh neighborhood grocery TAM, scaling to 300 stores by YE2027 with a 3,000-store ($3.3B GMV / ~$500M EBITDA) medium-term ambition.",
        "**Pillar 3 — Disciplined Türkiye Optionality (93.51% Hepsiburada + Hepsi Bank A.Ş.):** Kaspi's strategic entry into Türkiye's 85-million consumer market has progressed from marketplace acquisition to full ecosystem assembly. Management raised Hepsiburada ownership from 65.41% to 93.51%, completed the acquisition of Rabobank A.Ş. (renamed Hepsi Bank A.Ş.) on July 14, 2026, and launched Hepsicredit shopping loans (funding ~8% of Hepsiburada smartphone GMV by October 2026). While we conservatively carry Türkiye at just $1,370M ($7.18/ADS) in our SOTP—reflecting live NASDAQ market value plus $300M initial bank capital—narrowing even part of the 3.7x purchase-frequency gap between Hepsiburada (6.7 orders/user) and Kazakhstan (24.8) as investments moderate in 2027 offers substantial asymmetric upside.",
        "**Pillar 4 — Fortress Capitalization (21.1% Basel III Tier 1) Supporting a ~10% Cash Dividend Yield:** Unlike leveraged fintech peers, Kaspi combines 40%+ ROE with deep regulatory buffers (14.3% NBRK Tier 1 vs. 10.5% SIFI minimum; 21.1% Basel III Tier 1 at Q3 2026) and proven global bond market access ($1.25B investment-grade Eurobonds issued in 2025–2026). Management resumed quarterly dividends in 2026, raising the quarterly payout 18% to KZT 1,000/ADS in September and proposing another KZT 1,000/ADS for December 2026—implying a KZT 4,000/yr ($9.05/ADS) annualized cash dividend yield of 10.0% at $90.53 alongside opportunistic ADS buybacks.",
    ]
    for tp in thesis_pillars:
        add_bullet(doc, tp, symbol="■ ", size=9.3, space_after=4.0)

    add_chart(doc, "chart_05_superapp_penetration_funnel.png",
              "Figure 2 - Kazakhstan Super App Cross-Sell Runway Across Consumers & Merchants (YE2025)",
              "KSPI FY2025 Form 20-F Item 4.B (as of December 31, 2025).", width_in=5.95)
    add_chart(doc, "chart_16_turkiye_engagement_gap.png",
              "Figure 3 - Türkiye Expansion Runway: Hepsiburada vs. Kaspi.kz Kazakhstan Benchmarks (FY2025)",
              "KSPI Q4 & FY2025 Financial Results Form 6-K (filed 2026-03-02).", width_in=5.95)

    add_section_bar(doc, "2.2 Balanced Risk Assessment (12 Material Risks Across 4 Categories)", level=2)
    render_md_lines(doc, research_secs.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # SECTION 3: COMPANY 101 — OVERVIEW, HISTORY & MANAGEMENT (TASK 1 VERBATIM)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "3. COMPANY OVERVIEW, HISTORY & MANAGEMENT (COMPANY 101)", level=1)
    add_section_bar(doc, "3.1 Company Overview", level=2)
    render_md_lines(doc, research_secs.get("1. COMPANY OVERVIEW", []))
    add_section_bar(doc, "3.2 Company History & Strategic Evolution", level=2)
    render_md_lines(doc, research_secs.get("2. COMPANY HISTORY", []))
    add_section_bar(doc, "3.3 Management Team & Corporate Governance", level=2)
    render_md_lines(doc, research_secs.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))
    add_chart(doc, "chart_17_ownership_structure.png",
              "Figure 4 - Shareholder Ownership Structure Evolution (Q3 2026 vs. YE2025)",
              "KSPI 9M 2026 Unaudited Interim Financial Information Form 6-K Note 1 (filed 2026-11-12).", width_in=5.85)

    # =========================================================================
    # SECTION 4: PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITION (TASK 1 VERBATIM)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "4. PRODUCTS, CUSTOMERS, INDUSTRY & COMPETITIVE LANDSCAPE", level=1)
    add_section_bar(doc, "4.1 Products & Services Portfolio", level=2)
    render_md_lines(doc, research_secs.get("4. PRODUCTS & SERVICES", []))
    add_section_bar(doc, "4.2 Customers & Go-to-Market Flywheel", level=2)
    render_md_lines(doc, research_secs.get("5. CUSTOMERS & GO-TO-MARKET", []))
    add_section_bar(doc, "4.3 Industry Overview & Regulatory Environment", level=2)
    render_md_lines(doc, research_secs.get("6. INDUSTRY OVERVIEW", []))
    add_chart(doc, "chart_06_fx_macro_kzt_try.png",
              "Figure 5 - Macroeconomic FX Backdrop: USD/KZT Appreciation vs. USD/TRY Depreciation (2024–2026)",
              "yfinance daily FX closing prices KZT=X and TRY=X through 2026-11-27.", width_in=5.85)
    add_section_bar(doc, "4.4 Competitive Landscape & Moat Assessment", level=2)
    render_md_lines(doc, research_secs.get("7. COMPETITIVE LANDSCAPE", []))
    add_section_bar(doc, "4.5 Total Addressable Market (TAM) & Runway", level=2)
    render_md_lines(doc, research_secs.get("8. MARKET OPPORTUNITY (TAM)", []))

    # =========================================================================
    # SECTION 5: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS (TASK 2 EXCEL EXTRACTS)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "5. FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIO ANALYSIS", level=1)

    add_section_bar(doc, "5.1 Historical Performance & 9M 2026 Operating Run-Rate", level=2)
    add_para(doc, "Kaspi.kz has compounded consolidated IFRS revenue from KZT 1,913.5B in FY2023A to KZT 4,046.1B in FY2025A (+45.4% 2Y CAGR, boosted by eleven months of Hepsiburada consolidation alongside +18.7% organic growth in Kazakhstan & Other) and KZT 4,456.5B on an LTM Q3 2026A basis (9M 2026 revenue +14.2% YoY to KZT 3,310.0B). Profitability in FY2025–9M 2026 transitioned through a deliberate investment and regulatory reset: consolidated IFRS net margin stepped down from 41.7% (FY2024A) to 26.4% (FY2025A) and 23.9% (9M 2026A) due to (1) consolidating Hepsiburada's lower-margin 1P retail revenue (~1/3 of GMV) at near EBITDA breakeven, (2) a +150 bps jump in Kazakh deposit funding cost to 14.9%, (3) higher non-interest-bearing NBRK reserve balances (KZT 492.7B at Q3 2026 vs. KZT 57.3B at YE2024), and (4) Kazakhstan's bank CIT hike from 20% to 25% lifting Kaspi's consolidated effective tax rate from 19.0% (9M 2025) to 21.7% (9M 2026). Crucially, management reiterated FY2026 guidance of ~5% consolidated Adjusted EBITDA growth (9M 2026 actual +5.0% YoY to KZT 1,172.7B), confirming underlying core earnings resilience.")

    add_chart(doc, "chart_02_revenue_growth.png",
              "Figure 6 - Consolidated IFRS Revenue (KZT Billions) & YoY Growth (FY2023A–FY2030E)",
              "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 7 - Gross Segment Revenue Mix by Operating Platform (FY2023A–FY2030E)",
              "KSPI FY2025 Form 20-F Note 5, 9M 2026 Form 6-K Note 5, internal draft model [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 8 - Geographic Revenue Breakdown: Kazakhstan Core vs. Türkiye (FY2023A–FY2030E)",
              "KSPI FY2025 Form 20-F Note 5, 9M 2026 Form 6-K Note 5, internal draft model [ASSUMPTION].", width_in=5.85)

    # Segment & Geographic Revenue Table from Excel (`Revenue Model`)
    t_cols = ["C", "D", "E", "G", "H", "I", "J", "K", "L"]
    t_hdrs = ["Segment & Geographic Revenue (KZT Billions)", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_tbl_rows = [
        ["Payments Platform (KZ)"] + [f"{ws_rev[f'{c}7'].value/1000:,.1f}" for c in t_cols],
        ["Marketplace — Kazakhstan Core"] + [f"{ws_rev[f'{c}9'].value/1000:,.1f}" for c in t_cols],
        ["Marketplace — Türkiye (Hepsiburada)"] + [f"{ws_rev[f'{c}11'].value/1000:,.1f}" for c in t_cols],
        ["Fintech Platform (Kaspi Bank + Hepsi)"] + [f"{ws_rev[f'{c}15'].value/1000:,.1f}" for c in t_cols],
        ["Intergroup & Customer Rewards"] + [f"{(ws_rev[f'{c}17'].value+ws_rev[f'{c}19'].value)/1000:,.1f}" for c in t_cols],
        ["Consolidated IFRS Revenue (KZT Billions)"] + [f"{ws_rev[f'{c}20'].value/1000:,.1f}" for c in t_cols],
        ["  Kazakhstan & Other Share (% Seg Rev)"] + [fmt_pct(ws_rev[f"{c}25"].value) for c in t_cols],
        ["  Türkiye Share (% Seg Rev)"] + [fmt_pct(ws_rev[f"{c}27"].value) for c in t_cols],
        ["Consolidated Revenue (USD M, End FX)"] + [fmt_usdm(ws_rev[f"{c}51"].value) for c in t_cols],
    ]
    add_data_table(
        doc, t_hdrs, rev_tbl_rows,
        title="Table 1 - Segment & Geographic Revenue Model Summary (FY2023A–FY2030E Base Case)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Revenue Model tab), Form 20-F & 9M 2026 Form 6-K [ASSUMPTION].",
        highlight_rows={5}, bold_rows={8}, font_size=7.4,
        col_widths=[2.15, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55]
    )

    add_section_bar(doc, "5.2 Projection Assumptions & Operating Drivers (FY2026E–FY2030E)", level=2)
    add_para(doc, "Our 5-year Base Case forecast (`FY2026E–FY2030E`, `[ASSUMPTION]`) compounds consolidated IFRS revenue at a **13.1% KZT CAGR** (from KZT 4,046.1B in FY2025A to KZT 7,496.8B in FY2030E) and attributable net income at a **14.2% KZT CAGR** (to KZT 2,084.3B in FY2030E; **+13.7% USD Diluted EPS CAGR** from `$11.06` in FY2025A to `$20.97` in FY2030E after explicitly absorbing **-4.5%/yr KZT depreciation** from 442.14 to 527.26 KZT/USD):")
    proj_assumps = [
        "**Payments Platform (`9.5%` FY27–30E Avg Growth `[ASSUMPTION]`):** TPV scales from KZT 44.2T (FY25A) to KZT 79.9T (FY30E) led by Kaspi Pay QR, B2B Payments (+45% YoY in FY25), and Kaspi Alaqan palm-pay adoption, partially offset by gradual take-rate drift (-3 bps/yr from 1.01% to 0.89%).",
        "**Kazakhstan Marketplace (`16.5%` FY27–30E Avg Growth `[ASSUMPTION]`):** Driven by rebounding smartphone volumes, 3P e-Commerce take-rate expansion from Kaspi Advertising and Delivery (VAS), Kasper AI conversion uplift, 1P e-Grocery scaling, and 300+ Magnum Daily franchised convenience stores by YE2027.",
        "**Türkiye / Hepsiburada (`13.0%` FY27–30E KZT Growth `[ASSUMPTION]`):** Reflects strong local TRY order growth (+11% frequency) and Hepsicredit BNPL adoption, conservatively discounted for ongoing TRY/KZT FX translation drag. Standalone Türkiye EBITDA margin expands gradually from ~0% (FY26E) to 5.0% by FY2030E as marketing intensity moderates.",
        "**Fintech Loan Book, Funding Costs & Credit Quality (`12.5%` Loan Growth `[ASSUMPTION]`):** Net loans expand from KZT 7.17T (FY25A) to KZT 12.8T (FY30E), funded by sticky 94%-KZT customer deposits (87.5% interest-bearing term deposits, 12.5% zero-cost current accounts per Q3 2026 Note 13). Average deposit cost of funding peaks at 14.5% in FY2026E before stepping down -200 bps across FY2027E–FY2028E (following NBRK's 225 bps cuts and Kaspi's Aug/Oct 2026 cuts) to 12.1% by FY2030E. Cost of Risk is modeled conservatively at **2.4%** (above the 2.0%–2.2% FY23–25 historical range) to reflect elevated 6.9% NPLs.",
        "**Taxes, CapEx, SBC & Capital Returns (`[ASSUMPTION]`):** Consolidated effective tax rate stabilizes at **22.0%** (reflecting Kazakhstan's 25% bank CIT and 10% govt securities tax); CapEx averages 4.2% of revenue (Postomats, Alaqan terminals, Magnum Daily store refits); SBC (~0.32% of revenue) is strictly expensed in IFRS Net Income and Distributable Cash Flow; cash dividends represent 68% of attributable net income plus 5% opportunistic ADS buybacks.",
    ]
    for pa in proj_assumps:
        add_bullet(doc, pa, symbol="• ", size=9.1, space_after=3.2)

    add_chart(doc, "chart_07_payments_tpv_takerate.png",
              "Figure 9 - Payments Platform TPV (KZT Trillions) & Take Rate Mix Evolution (FY2023A–FY2030E)",
              "KSPI FY2025 Form 20-F Item 5.A, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_08_marketplace_gmv_takerate.png",
              "Figure 10 - Marketplace GMV (Kazakhstan vs. Türkiye) & Consolidated Take-Rate Expansion",
              "KSPI FY2025 Form 20-F Item 5.A, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_09_fintech_loans_deposits_cof.png",
              "Figure 11 - Fintech Net Loans vs. Customer Deposits (KZT T) & Deposit Funding Cost Inflection",
              "KSPI FY2025 Form 20-F, Q1–Q3 2026 Form 6-Ks, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_10_profitability_margins.png",
              "Figure 12 - Consolidated Margin Reset & FY2027E–FY2030E Re-Expansion",
              "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_11_ebitda_net_income_usd_eps.png",
              "Figure 13 - Attributable Net Income (KZT B) & FX-Adjusted Diluted EPS (USD/ADS)",
              "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_12_distributable_fcf_dividends.png",
              "Figure 14 - Distributable Equity Cash Flow (FCFE, USD M) vs. Dividends & Buybacks",
              "KSPI FY2025 Form 20-F, Q3 2026 Form 6-K, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_13_credit_quality_npl_cor.png",
              "Figure 15 - Credit Quality Dashboard: Gross NPL Ratio (90+ DPD) vs. Cost of Risk",
              "KSPI FY2025 Form 20-F Note 12, 9M 2026 Form 6-K Note 11, internal draft model [ASSUMPTION].", width_in=5.8)
    add_chart(doc, "chart_15_capital_adequacy_roe.png",
              "Figure 16 - Fortress Bank Capital Adequacy (Basel III & NBRK Tier 1) & Sustained 40%+ ROE",
              "KSPI FY2025 Form 20-F, 9M 2026 Form 6-K Note 18, internal draft model [ASSUMPTION].", width_in=5.8)

    add_section_bar(doc, "5.3 Bear / Base / Bull Scenario Analysis", level=2)
    add_para(doc, "All three financial and valuation scenarios operate through a single workbook-wide Case selector (`Scenarios!C4`), maintaining 0.00 Balance Sheet and Cash Flow tie-out checks across every case. Our probability-weighted expected value (`25% Bear / 55% Base / 20% Bull`) equals **$148.09/ADS**—within 0.7% of our `$149.06` Base Blended Target:")
    sc_tbl_rows = [
        ["Bear Case (Case = 1)", "25%", "7.6%", "8.0%/yr", "3.4%", "14.79%", "$11.64", "$85.80 ($86)", "-5.0%"],
        ["Base Case (Case = 2)", "55%", "13.1%", "4.5%/yr", "2.4%", "13.29%", "$15.45", "$149.06 ($149)", "+64.6%"],
        ["Bull Case (Case = 3)", "20%", "17.7%", "2.0%/yr", "1.9%", "12.29%", "$18.35", "$223.29 ($223)", "+146.3%"],
        ["Prob.-Weighted EV", "100%", "—", "—", "—", "—", "—", "$148.09", "+63.6%"],
    ]
    add_data_table(
        doc,
        ["Scenario", "Prob.", "5Y Rev CAGR", "KZT Depr.", "CoR", "Ke_USD", "FY27E EPS", "Blended Target", "Implied Ret."],
        sc_tbl_rows,
        title="Table 2 - Bear / Base / Bull Scenario Driver & Valuation Reconciliation [ASSUMPTION]",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs; live Case=1/2/3 toggles).",
        highlight_rows={1, 3}, font_size=8.0,
        col_widths=[1.35, 0.50, 0.75, 0.70, 0.55, 0.65, 0.75, 1.15, 0.70]
    )
    add_chart(doc, "chart_14_scenario_revenue_eps_comparison.png",
              "Figure 17 - Bear / Base / Bull Scenario Outputs: FY2030E Revenue, FY2027E EPS & Implied Targets",
              "KSPI_Financial_Model_2026-11-30.xlsx (Scenarios & Valuation Summary tabs) [ASSUMPTION].", width_in=5.9)

    # =========================================================================
    # SECTION 6: VALUATION ANALYSIS (TASK 3 RECONCILED TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "6. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_bar(doc, "6.1 USD Cost of Equity (Ke_USD) & Bank-Hybrid Methodology", level=2)
    add_para(doc, "Because Kaspi Bank's KZT 8.45 trillion of customer deposits and bank funding liabilities are operating financial liabilities rather than industrial corporate debt, we strictly avoid EV/EBITDA corporate-debt distortions and apply an **Equity-Level Valuation Architecture**. Our USD Cost of Equity (`Ke_USD = 13.29%` in Base Case) anchors to the live U.S. 10-Year Treasury yield (`4.94%`, `^TNX` close on 2026-11-27), a `1.05` equity beta (149-week NASDAQ regression beta `1.022` plus EM buffer), a `5.00%` mature US ERP, and a `3.10%` blended Kazakhstan/Türkiye Country Risk Premium (`CRP`). By Fisher parity with our `4.50%/yr` KZT depreciation path, this implies a local KZT Cost of Equity (`Ke_KZT`) of `18.39%`—closely consistent with Kazakhstan's `13.92%` 10-year MEUKAM sovereign yield plus a `~4.5%` local equity spread.")

    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury, ^TNX 2026-11-27)", "4.94%", "4.94%", "4.94%", "Live yfinance ^TNX close 4.936%"],
        ["Equity Beta (vs. S&P 500)", "1.05x", "1.05x", "1.05x", "149-wk NASDAQ beta 1.022 + buffer"],
        ["Mature Market Equity Risk Premium (US ERP)", "5.00%", "5.00%", "5.00%", "Institutional US implied ERP"],
        ["Blended Country Risk Premium (90% KZ + 10% TR)", "4.60%", "3.10%", "2.10%", "Aligned with 5.90% USD Eurobond"],
        ["WACC / USD Cost of Equity (Ke_USD, 100% Equity)", "14.79%", "13.29%", "12.29%", "100% Equity Weight (Bank-Hybrid)"],
        ["Annual KZT/USD Depreciation (FY27E–FY30E)", "8.00%", "4.50%", "2.00%", "KZ-US inflation differential"],
        ["Implied KZT Cost of Equity (Fisher Parity Memo)", "23.97%", "18.39%", "14.54%", "vs. KZ 10Y MEUKAM 13.92%"],
    ]
    add_data_table(
        doc, ["Discount Rate Component", "Bear", "Base", "Bull", "Source / Basis"], wacc_rows,
        title="Table 3 - WACC / USD Cost of Equity (Ke_USD) & Fisher-Parity KZT Cross-Check",
        source="KSPI_Financial_Model_2026-11-30.xlsx (WACC tab), yfinance ^TNX (2026-11-27), World Government Bonds.",
        highlight_rows={4}, bold_rows={6}, font_size=8.1, col_widths=[2.75, 0.70, 0.70, 0.70, 2.25]
    )

    add_section_bar(doc, "6.2 Equity-Level Excess-Capital DCF / DDM & Sensitivity Stress Tests (50% Weight)", level=2)
    dcf_cols = ["C", "D", "E", "F", "G"]
    dcf_rows = [
        ["Net Income Attributable (KZT Billions, SBC Expensed)"] + [f"{ws_dcf[f'{c}19'].value/1000:,.1f}" for c in dcf_cols],
        ["Less: Required RWA Capital Retention (18% ΔLoans)"] + [f"{ws_dcf[f'{c}20'].value/1000:,.1f}" for c in dcf_cols],
        ["Less: Hepsi Bank Cap. & Magnum Daily Reserve"] + [f"{ws_dcf[f'{c}21'].value/1000:,.1f}" for c in dcf_cols],
        ["Distributable Equity Cash Flow (KZT Billions)"] + [f"{ws_dcf[f'{c}22'].value/1000:,.1f}" for c in dcf_cols],
        ["Projected Period-End FX (KZT / USD, -4.5%/yr)"] + [f"{ws_dcf[f'{c}23'].value:.2f}" for c in dcf_cols],
        ["Distributable Equity Cash Flow (USD M)"] + [fmt_usdm(ws_dcf[f"{c}25"].value) for c in dcf_cols],
        ["Mid-Year Discount Factor (Ke_USD = 13.29%)"] + [f"{ws_dcf[f'{c}27'].value:.4f}" for c in dcf_cols],
        ["PV of Explicit USD Distributable Equity CF ($M)"] + [fmt_usdm(ws_dcf[f"{c}28"].value) for c in dcf_cols],
    ]
    add_data_table(
        doc, ["Equity Cash Flow Line (Base Case, KZT Billions)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"], dcf_rows,
        title="Table 4 - 5-Year Explicit Equity-Level Distributable Cash Flow Forecast (KZT Billions -> USD M)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (DCF & Cash Flow Statement tabs) [ASSUMPTION].",
        highlight_rows={5, 7}, bold_rows={3}, font_size=8.0, col_widths=[3.1, 0.8, 0.8, 0.8, 0.8, 0.8]
    )

    add_para(doc, f"Summing the 5-year explicit PV (**${S['dcf_pv_exp_m']:,.1f}M**, 33.7%) and mid-year discounted perpetuity terminal value at `g_USD = 3.00%` (**${S['dcf_pv_tv_m']:,.1f}M**, **66.3%** of total equity value—squarely within the 50%–70% institutional benchmark) yields **$29,525.1M** total intrinsic equity value, or **$154.77 per diluted ADS** (`190.76M` ADSs, +71.0% vs. `$90.53`). Cross-checking via an **8.5x Exit P/E** on FY2030E USD Net Income discounted strictly at end-of-year `(1+Ke)^5.0` yields **$146.53/ADS**, corroborating our perpetuity result.")

    # Embed BOTH 5x5 Sensitivity Heatmaps!
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 18 - DCF 5x5 Sensitivity Heatmap: USD Cost of Equity (Ke) vs. Terminal Growth (g)",
              "KSPI_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT sensitivity grid; center = $154.77) [ASSUMPTION].", width_in=5.5)
    add_chart(doc, "chart_29_fx_stress_sensitivity_heatmap.png",
              "Figure 19 - FX Stress 5x5 Sensitivity Heatmap: USD Cost of Equity (Ke) vs. Annual KZT/USD Depreciation",
              "KSPI_Financial_Model_2026-11-30.xlsx (DCF tab live FX stress grid; Base 4.5%/yr = $154.77) [ASSUMPTION].", width_in=5.5)

    add_section_bar(doc, "6.3 Sum-of-the-Parts (SOTP) Valuation (30% Weight)", level=2)
    sotp_rows = []
    for r in range(7, 13):
        name = ws_sotp[f"B{r}"].value
        ni_k = ws_sotp[f"C{r}"].value or 0
        ni_u = ws_sotp[f"D{r}"].value or 0
        mult = ws_sotp[f"E{r}"].value
        mult_s = f"{mult:.1f}x" if isinstance(mult, (int, float)) and r != 11 else (f"{mult*100:.1f}%" if r == 11 else str(mult))
        sotp_rows.append([
            name,
            f"{ni_k/1000:,.1f}" if ni_k else "—",
            fmt_usdm(ni_u) if ni_u else "—",
            mult_s,
            fmt_usdm(ws_sotp[f"F{r}"].value),
            fmt_usdm(ws_sotp[f"G{r}"].value),
            fmt_usdm(ws_sotp[f"H{r}"].value),
            fmt_usd(ws_sotp[f"I{r}"].value),
        ])
    add_data_table(
        doc,
        ["Operating Pillar / Asset", "FY27E NI (KZTB)", "FY27E NI ($M)", "Basis", "Low ($M)", "Base ($M)", "High ($M)", "Base $/ADS"],
        sotp_rows,
        title="Table 5 - Sum-of-the-Parts (SOTP) Valuation Summary (FY2027E Basis)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (SOTP tab), live NASDAQ HEPS MCap ($1,144.5M) as of 2026-11-27 [ASSUMPTION].",
        highlight_rows={5}, font_size=7.6, col_widths=[2.15, 0.72, 0.70, 0.68, 0.70, 0.72, 0.72, 0.71]
    )
    add_chart(doc, "chart_30_sotp_value_bridge.png",
              "Figure 20 - Sum-of-the-Parts (SOTP) Equity Value Bridge per ADS (USD)",
              "KSPI_Financial_Model_2026-11-30.xlsx (SOTP tab) [ASSUMPTION].", width_in=5.85)

    add_section_bar(doc, "6.4 Comparable Company Analysis (20% Weight)", level=2)
    comp_rows = []
    for r in list(range(6, 15)) + [16, 17, 18, 19, 20, 22]:
        nm = ws_cc[f"B{r}"].value
        mcap = fmt_usdm(ws_cc[f"E{r}"].value) if isinstance(ws_cc[f"E{r}"].value, (int, float)) else "—"
        revg = fmt_pct(ws_cc[f"G{r}"].value) if isinstance(ws_cc[f"G{r}"].value, (int, float)) else "—"
        nmgn = fmt_pct(ws_cc[f"I{r}"].value) if isinstance(ws_cc[f"I{r}"].value, (int, float)) else "—"
        roe = fmt_pct(ws_cc[f"K{r}"].value) if isinstance(ws_cc[f"K{r}"].value, (int, float)) else "—"
        lpe = f"{ws_cc[f'L{r}'].value:.1f}x" if isinstance(ws_cc[f"L{r}"].value, (int, float)) else str(ws_cc[f"L{r}"].value)
        fpe = f"{ws_cc[f'M{r}'].value:.1f}x" if isinstance(ws_cc[f"M{r}"].value, (int, float)) else str(ws_cc[f"M{r}"].value)
        pb = f"{ws_cc[f'N{r}'].value:.1f}x" if isinstance(ws_cc[f"N{r}"].value, (int, float)) else str(ws_cc[f"N{r}"].value)
        dy = fmt_pct(ws_cc[f"O{r}"].value) if isinstance(ws_cc[f"O{r}"].value, (int, float)) else "—"
        comp_rows.append([nm, mcap, revg, nmgn, roe, lpe, fpe, pb, dy])
    add_data_table(
        doc,
        ["Company / Statistic", "MCap ($M)", "Rev Gr.", "Net Mgn", "ROE", "LTM P/E", "Fwd P/E", "P / B", "Div Yld"],
        comp_rows,
        title="Table 6 - Global EM SuperApp, Fintech & High-ROE Digital Bank Comparable Companies (USD-Normalized)",
        source="yfinance live market close & LTM financials as of 2026-11-27; KSPI_Financial_Model_2026-11-30.xlsx (Comparable Companies tab).",
        highlight_rows={11, 14}, bold_rows={9, 10, 12, 13}, font_size=7.6,
        col_widths=[1.95, 0.78, 0.62, 0.64, 0.62, 0.62, 0.62, 0.60, 0.65]
    )
    add_chart(doc, "chart_31_comps_roe_vs_pe_scatter.png",
              "Figure 21 - Peer Benchmarking: Return on Equity (ROE %) vs. LTM P/E Multiple",
              "yfinance live quotes (2026-11-27) & KSPI_Financial_Model_2026-11-30.xlsx.", width_in=5.85)

    add_section_bar(doc, "6.5 Blended Valuation Summary, Football Field & Catalysts", level=2)
    vs_rows = [
        ["Equity-Level Excess-Capital DCF (Perpetuity)", fmt_usd(ws_val["C16"].value), fmt_usd(ws_val["D16"].value), fmt_usd(ws_val["E16"].value), "50%", fmt_usd(ws_val["G16"].value)],
        ["Sum-of-the-Parts (KZ Core + Türkiye)", fmt_usd(ws_val["C17"].value), fmt_usd(ws_val["D17"].value), fmt_usd(ws_val["E17"].value), "30%", fmt_usd(ws_val["G17"].value)],
        ["Trading Comps (7.5x–10.5x FY27E P/E)", fmt_usd(ws_val["C18"].value), fmt_usd(ws_val["D18"].value), fmt_usd(ws_val["E18"].value), "20%", fmt_usd(ws_val["G18"].value)],
        ["Blended 12-Month Target Price (Raw)", fmt_usd(ws_val["C19"].value), fmt_usd(ws_val["D19"].value), fmt_usd(ws_val["E19"].value), "100%", fmt_usd(ws_val["G19"].value)],
        ["Rounded 12M Target Price / Rating", "—", "$149.00", "—", "BUY", f"+{S['implied_return_pct']:.1f}% (+{S['total_return_pct']:.1f}% TR)"],
        ["Cross-Check: DCF Exit P/E (8.5x FY30E NI)", fmt_usd(ws_val["C20"].value), fmt_usd(ws_val["D20"].value), fmt_usd(ws_val["E20"].value), "0%", "$0.00"],
    ]
    add_data_table(
        doc, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted / Metric"], vs_rows,
        title="Table 7 - Blended 12-Month Price Target Reconciliation (USD per ADS)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) [ASSUMPTION].",
        highlight_rows={3, 4}, font_size=8.1, col_widths=[2.55, 0.85, 0.85, 0.85, 0.65, 1.35]
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 22 - Valuation Football Field Summary (NASDAQ: KSPI, USD per ADS)",
              "KSPI_Financial_Model_2026-11-30.xlsx (Valuation Summary tab), yfinance 52W range (2026-11-27) [ASSUMPTION].", width_in=5.95)

    # =========================================================================
    # APPENDIX A: EXTENDED INTEGRATED 3-STATEMENT MODEL TABLES
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "APPENDIX A: EXTENDED INTEGRATED FINANCIAL MODEL TABLES (BASE CASE)", level=1)

    # Table A1: Consolidated Income Statement (KZT B)
    is_rows_ext = [
        ("Net fee revenue", 7), ("Interest revenue", 8), ("Retail revenue", 9), ("Other gains", 10),
        ("Total Consolidated Revenue", 11), ("Interest expenses & fees", 14), ("Transaction expenses", 15),
        ("Cost of goods & services", 16), ("Technology & product dev", 17), ("Sales & marketing", 18),
        ("General & administrative", 19), ("Provision expenses (ECL)", 20), ("Net Income Before Tax (EBT)", 23),
        ("Income tax expense", 25), ("Consolidated Net Income", 27), ("Attributable to Shareholders", 29),
        ("Attributable to NCI", 30), ("Adjusted EBITDA (Non-IFRS)", 43),
    ]
    a1_data = [[lab] + [f"{ws_is[f'{c}{r}'].value/1000:,.1f}" for c in t_cols] for lab, r in is_rows_ext]
    add_data_table(
        doc, ["Income Statement (KZT Billions)", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        a1_data, title="Table A1 - Consolidated Statement of Profit or Loss (IFRS Primary + Non-IFRS Adj. EBITDA)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Income Statement tab), Form 20-F & 9M 2026 Form 6-K [ASSUMPTION].",
        highlight_rows={4, 14, 15, 17}, bold_rows={12}, font_size=7.3,
        col_widths=[2.15, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55]
    )

    # Table A2: Consolidated Balance Sheet (KZT B)
    bs_cols = ["C", "D", "E", "F", "H", "I", "J", "K", "L"]
    bs_rows_ext = [
        ("Cash & cash equivalents", 7), ("Mandatory NBRK cash balances", 8), ("Due from banks", 9),
        ("Investment securities & deriv.", 10), ("Loans to customers (net)", 11), ("PP&E & intangible assets", 12),
        ("Goodwill", 13), ("Inventory & other assets", -1), ("TOTAL ASSETS", 16),
        ("Customer accounts (deposits)", 20), ("Debt securities & sub debt", -2), ("Trade, DTL & other liabilities", -3),
        ("TOTAL LIABILITIES", 26), ("Equity Attributable to Parent", 35), ("Non-Controlling Interest", 36),
        ("TOTAL EQUITY", 37), ("Balance Check (A - L - E)", 39),
    ]
    a2_data = []
    for lab, r in bs_rows_ext:
        if r == -1:
            vals = [f"{(ws_bs[f'{c}14'].value + ws_bs[f'{c}15'].value)/1000:,.1f}" for c in bs_cols]
        elif r == -2:
            vals = [f"{(ws_bs[f'{c}21'].value + ws_bs[f'{c}22'].value)/1000:,.1f}" for c in bs_cols]
        elif r == -3:
            vals = [f"{(ws_bs[f'{c}19'].value + ws_bs[f'{c}23'].value + ws_bs[f'{c}24'].value + ws_bs[f'{c}25'].value)/1000:,.1f}" for c in bs_cols]
        elif r == 39:
            vals = [f"{ws_bs[f'{c}39'].value:.2f}" for c in bs_cols]
        else:
            vals = [f"{ws_bs[f'{c}{r}'].value/1000:,.1f}" for c in bs_cols]
        a2_data.append([lab] + vals)
    add_data_table(
        doc, ["Balance Sheet (KZT Billions)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        a2_data, title="Table A2 - Consolidated Statement of Financial Position (IFRS; Balance Check = 0.00)",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Balance Sheet tab), Form 20-F & 9M 2026 Form 6-K [ASSUMPTION].",
        highlight_rows={8, 12, 15, 16}, bold_rows={4, 9, 13}, font_size=7.3,
        col_widths=[2.15, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55]
    )

    # Table A3: Cash Flow Statement & Distributable Equity CF (KZT B / USD M)
    cf_rows_ext = [
        ("Net Cash from Operations (CFO)", 16, 1000.0, False),
        ("Net CapEx & Intangibles", 19, 1000.0, False),
        ("Net Cash from Investing (CFI)", 22, 1000.0, False),
        ("Dividends Paid to Shareholders", 25, 1000.0, False),
        ("ADS Share Buybacks", 27, 1000.0, False),
        ("Net Cash from Financing (CFF)", 30, 1000.0, False),
        ("Ending Cash & Equivalents", 34, 1000.0, False),
        ("Cash Tie-Out Check (CF - BS)", 35, 1.0, False),
        ("Distributable Equity CF (USD M)", 42, 1.0, True),
    ]
    a3_data = []
    for lab, r, sc, is_usd in cf_rows_ext:
        if r == 35:
            vals = [f"{ws_cf[f'{c}35'].value:.2f}" for c in t_cols]
        elif is_usd:
            vals = [fmt_usdm(ws_cf[f"{c}{r}"].value) for c in t_cols]
        else:
            vals = [f"{ws_cf[f'{c}{r}'].value/sc:,.1f}" for c in t_cols]
        a3_data.append([lab] + vals)
    add_data_table(
        doc, ["Cash Flow Highlights (KZT Billions)", "FY23A", "FY24A", "FY25A", "LTM26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        a3_data, title="Table A3 - Consolidated Cash Flow Statement & Distributable Equity Cash Flow Bridge",
        source="KSPI_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab) [ASSUMPTION].",
        highlight_rows={0, 6, 7, 8}, font_size=7.3,
        col_widths=[2.15, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55, 0.55]
    )

    # =========================================================================
    # APPENDIX B: DATA SOURCES & REFERENCES (CLICKABLE HYPERLINKS)
    # =========================================================================
    doc.add_page_break()
    add_section_bar(doc, "APPENDIX B: DATA SOURCES & REFERENCES", level=1)
    sources = [
        ("SEC EDGAR — FY2025 Annual Report on Form 20-F (filed 2026-03-16, CIK 0001985487)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000008/kspi-20251231.htm"),
        ("SEC EDGAR — FY2024 Annual Report on Form 20-F (filed 2025-03-10, CIK 0001985487)", "https://www.sec.gov/Archives/edgar/data/1985487/000095017025035904/kspi-20241231.htm"),
        ("SEC EDGAR — Q3 & 9M 2026 Unaudited IFRS Interim Financial Information (Form 6-K, filed 2026-11-12)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000032/kspi-ex99_1.htm"),
        ("SEC EDGAR — Q3 & 9M 2026 Financial Results Press Release & EGM Dividend Notice (Form 6-K, filed 2026-11-09)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000030/kspi-ex99_1.htm"),
        ("SEC EDGAR — Q2 & 1H 2026 Financial Results Press Release (Form 6-K, filed 2026-08-10)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000024/kspi-ex99_1.htm"),
        ("SEC EDGAR — Q1 2026 Financial Results Press Release (Form 6-K, filed 2026-05-11)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000015/kspi-ex99_1.htm"),
        ("SEC EDGAR — $600M 5.900% Senior Unsecured Notes due 2031 Issuance (Form 6-K, filed 2026-04-24)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000013/kspi-ex99_1.htm"),
        ("SEC EDGAR — Q4 & FY2025 Financial Results Press Release (Form 6-K, filed 2026-03-02)", "https://www.sec.gov/Archives/edgar/data/1985487/000198548726000002/kspi-ex99_1.htm"),
        ("SEC EDGAR — XBRL CompanyFacts JSON (CIK 0001985487, live verified 2026-11-30)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001985487.json"),
        ("National Bank of the Republic of Kazakhstan (NBRK) — Monetary Policy & Base Rate (15.75%, Oct 2026)", "https://nationalbank.kz/en"),
        ("World Government Bonds — Kazakhstan 10-Year MEUKAM Sovereign Yield (13.92%, Nov 2026)", "http://www.worldgovernmentbonds.com/country/kazakhstan/"),
        ("Kaspi.kz Investor Relations — Presentations, Releases & Governance Disclosures", "https://ir.kaspi.kz/"),
    ]
    for label, url in sources:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3.0)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"
        r_b.font.size = Pt(9.0)
        r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_para(doc, "Market Data Note: Live equity closing prices, 52-week ranges, FX rates (KZT=X, TRY=X), US 10Y Treasury yield (^TNX), and peer financials were retrieved via Yahoo Finance (yfinance) anchored to market close 2026-11-27.", italic=True, size=8.5)

    # =========================================================================
    # APPENDIX C: MANDATORY DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_bar(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disclaimers = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It must not be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice:** This draft does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, American Depositary Share (ADS), or financial instrument. Investors should conduct independent due diligence and consult licensed financial, tax, and legal advisors.",
        "**Data Sources, IFRS/Non-IFRS Basis & Assumption Notice:** All historical financial statements are extracted from primary SEC EDGAR Form 20-F and Form 6-K IFRS filings (audited through FY2025 by Deloitte LLP; unaudited 9M 2026 interim financials). Non-IFRS Adjusted EBITDA is explicitly reconciled to IFRS Net Income. All forward financial projections, FX depreciation paths, Cost of Equity parameters, and valuation multiples represent illustrative internal analyst assumptions ([ASSUMPTION]) subject to human review.",
        "**Emerging-Market & Foreign Private Issuer Risk Notice:** JSC Kaspi.kz is a Kazakhstan-incorporated Foreign Private Issuer (NASDAQ: KSPI) operating across Kazakhstan and hyperinflationary Türkiye (IAS 29). Equity investments in emerging-market financial-technology hybrids involve heightened sovereign, regulatory, currency devaluation, governance, and liquidity risks.",
    ]
    for d in disclaimers:
        add_para(doc, d, space_after=4.5, size=8.8)

    sign_rows = [
        ["Lead Analyst Review:", "[ANALYST NAME — REVIEW REQUIRED]"],
        ["Supervisory Analyst Sign-Off:", "[SUPERVISORY REVIEW — PENDING]"],
        ["Draft Staging Date:", "2026-11-30 (Market Anchor: 2026-11-27)"],
        ["Distribution Status:", "INTERNAL DRAFT ONLY — DO NOT DISTRIBUTE"],
    ]
    add_data_table(doc, ["Review Control Field", "Status / Placeholder"], sign_rows, font_size=8.5, col_widths=[2.4, 4.7])

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled institutional DOCX draft: {OUT_DOCX} ({OUT_DOCX.stat().st_size/1024:.1f} KB)")


if __name__ == "__main__":
    main()
