#!/usr/bin/env python3
"""
GoDaddy Inc. (NYSE: GDDY) — Task 5 Institutional Initiation Report DOCX Assembler.
Builds research/companies/GDDY/reports/GDDY_Initiation_Report_2026-11-30.docx
directly from:
  - Task 1: GDDY_Research_Document_2026-11-30.md (Company 101 prose reused verbatim)
  - Task 2 & 3: GDDY_Financial_Model_2026-11-30.xlsx (data_only=True cached values)
  - Task 3: GDDY_Valuation_Analysis_2026-11-30.md
  - Task 4: 24 verified 300 DPI PNG charts in reports/charts/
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
from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parents[4]
GDDY_DIR = REPO_ROOT / "research/companies/GDDY"
MODEL_PATH = GDDY_DIR / "models/GDDY_Financial_Model_2026-11-30.xlsx"
TASK1_MD = GDDY_DIR / "reports/GDDY_Research_Document_2026-11-30.md"
TASK3_MD = GDDY_DIR / "reports/GDDY_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = GDDY_DIR / "reports/charts"
OUT_DOCX = GDDY_DIR / "reports/GDDY_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F7F9FC"
TOTAL_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
GREY_RGB = RGBColor(0x59, 0x59, 0x59)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
GREEN_RGB = RGBColor(0x1E, 0x6B, 0x34)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)


def set_cell_bg(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="D0D7DE", sz="4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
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
    r_pr.append(color)
    u = OxmlElement("w:u"); u.set(qn("w:val"), "single")
    r_pr.append(u)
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


def add_rich_runs(p, text: str, font_size: float = 9.5, base_color=DARK_RGB) -> None:
    """Convert inline **bold**, *italic*, and `code` cleanly into native Word runs (ZERO raw markdown!)."""
    # Strip markdown links [label](url) -> label (links handled in appendix)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1", text)
    # Remove backticks
    text = text.replace("`", "")
    # Split on **bold** first
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
        else:
            # Handle *italic* inside non-bold chunks
            subparts = re.split(r"(\*[^*]+\*)", part)
            for sp in subparts:
                if not sp:
                    continue
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    r = p.add_run(sp[1:-1])
                    r.italic = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color
                else:
                    r = p.add_run(sp)
                    r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.color.rgb = NAVY_RGB
        r.font.size = Pt(13.5 if level == 1 else (11.0 if level == 2 else 10.0))
        r.bold = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)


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
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    g = p.add_run(f"{glyph} ")
    g.bold = True; g.font.name = "Calibri"; g.font.size = Pt(font_size); g.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, font_size=font_size)


def add_chart(doc: Document, filename: str, caption: str, source: str, width_in: float = 6.0) -> None:
    img_path = CHARTS_DIR / filename
    assert img_path.is_file(), f"Missing chart: {img_path}"
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    cr = cap.add_run(caption)
    cr.bold = True; cr.font.name = "Calibri"; cr.font.size = Pt(9.5); cr.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sr = sp.add_run(f"Source: {source}")
    sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(8.0); sr.font.color.rgb = GREY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    title: str | None = None,
    source: str | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(6)
        tp.paragraph_format.space_after = Pt(2)
        tp.paragraph_format.keep_with_next = True
        tr = tp.add_run(title)
        tr.bold = True; tr.font.name = "Calibri"; tr.font.size = Pt(9.5); tr.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_bg(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row_obj = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        is_b = i in bold_rows or is_hi
        bg = TOTAL_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row_obj.cells[j]
            set_cell_bg(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.bold = is_b
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.color.rgb = DARK_RGB

    if source:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source}")
        sr.italic = True; sr.font.name = "Calibri"; sr.font.size = Pt(7.8); sr.font.color.rgb = GREY_RGB


def parse_task1_sections(md_text: str) -> dict[str, list[str]]:
    """Parse Task 1 markdown into numbered sections preserving every paragraph/bullet cleanly."""
    sections: dict[str, list[str]] = {}
    cur = None
    for raw in md_text.splitlines():
        line = raw.strip()
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        elif cur is not None:
            sections[cur].append(raw)
    return sections


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render markdown body lines cleanly into native Word paragraphs/subheadings/bullets."""
    for raw in lines:
        s = raw.strip()
        if not s or s == "---":
            continue
        if s.startswith("### "):
            add_section_heading(doc, s[4:].strip(), level=3)
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet_p(doc, s[2:].strip(), glyph="•")
        elif re.match(r"^\d+\.\s+", s):
            add_bullet_p(doc, re.sub(r"^\d+\.\s+", "", s), glyph="▪")
        else:
            add_body_p(doc, s)


def fmt_usd(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"({abs(v):,.1f})" if v < 0 else f"{v:,.1f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v*100:.1f}%"


def fmt_mult(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"{v:.1f}x"


def fmt_px(v) -> str:
    if v is None or isinstance(v, str):
        return str(v) if v is not None else "—"
    return f"${v:,.2f}"


def build_docx() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    task1_secs = parse_task1_sections(TASK1_MD.read_text(encoding="utf-8"))

    doc = Document()
    # Page Setup: 0.70" top/bottom, 0.70" left/right -> 7.1" usable width, charts <= 6.0"
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        section.top_margin = Inches(0.60)
        section.bottom_margin = Inches(0.60)
        section.left_margin = Inches(0.70)
        section.right_margin = Inches(0.70)
        section.different_first_page_header_footer = True

        # Subsequent pages header & footer
        hdr = section.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hdr.add_run("GoDaddy Inc. (NYSE: GDDY)  |  INITIATING COVERAGE (DRAFT)  |  November 30, 2026")
        hr.font.name = "Calibri"; hr.font.size = Pt(8.0); hr.font.color.rgb = GREY_RGB

        ftr = section.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.8); fr1.font.color.rgb = GREY_RGB
        r_pg = ftr.add_run(); r_pg.font.name = "Calibri"; r_pg.font.size = Pt(7.8); r_pg.font.color.rgb = GREY_RGB
        add_field(r_pg, "PAGE")
        fr2 = ftr.add_run(" of ")
        fr2.font.name = "Calibri"; fr2.font.size = Pt(7.8); fr2.font.color.rgb = GREY_RGB
        r_np = ftr.add_run(); r_np.font.name = "Calibri"; r_np.font.size = Pt(7.8); r_np.font.color.rgb = GREY_RGB
        add_field(r_np, "NUMPAGES")

        # First page footer
        fftr = section.first_page_footer.paragraphs[0]
        fftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ffr = fftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   See Appendix C for Disclosures & Disclaimers")
        ffr.font.name = "Calibri"; ffr.font.size = Pt(7.8); ffr.font.color.rgb = RED_RGB; ffr.bold = True

    # Set default Normal style font
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INITIATING COVERAGE TEARSHEET (STRICTLY 1 PAGE!)
    # =========================================================================
    banner_tbl = doc.add_table(rows=2, cols=1)
    banner_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_draft = banner_tbl.rows[0].cells[0]
    set_cell_bg(c_draft, RED_HEX); set_cell_margins(c_draft, top=28, bottom=28, left=80, right=80)
    pd1 = c_draft.paragraphs[0]; pd1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pd1.paragraph_format.space_before = Pt(0); pd1.paragraph_format.space_after = Pt(0)
    rd1 = pd1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rd1.bold = True; rd1.font.name = "Calibri"; rd1.font.size = Pt(8.5); rd1.font.color.rgb = WHITE_RGB

    c_hdr = banner_tbl.rows[1].cells[0]
    set_cell_bg(c_hdr, NAVY_HEX); set_cell_margins(c_hdr, top=55, bottom=55, left=90, right=90)
    ph1 = c_hdr.paragraphs[0]; ph1.paragraph_format.space_before = Pt(0); ph1.paragraph_format.space_after = Pt(0)
    rh1 = ph1.add_run("INITIATING COVERAGE   |   GoDaddy Inc. (NYSE: GDDY)   |   November 30, 2026")
    rh1.bold = True; rh1.font.name = "Calibri"; rh1.font.size = Pt(13.0); rh1.font.color.rgb = WHITE_RGB

    # Top 2-Column Tearsheet Grid: Left = Rating Box + Analyst Block; Right = Figure 1 Stock Chart
    top_grid = doc.add_table(rows=1, cols=2)
    top_grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    top_grid.autofit = False
    left_c, right_c = top_grid.rows[0].cells[0], top_grid.rows[0].cells[1]
    left_c.width = Inches(3.10); right_c.width = Inches(4.00)
    set_cell_margins(left_c, top=35, bottom=20, left=20, right=40)
    set_cell_margins(right_c, top=35, bottom=20, left=20, right=10)

    # Rating Box inside Left Column
    rbox = left_c.add_table(rows=10, cols=2)
    set_table_borders(rbox, color="D9E1F2", sz="4")
    rbox_data = [
        ("Rating (Standardized)", "BUY"),
        ("Current Price (2026-11-27)", "$103.07"),
        ("12-Month Target Price", "$155.00 (+50.4%)"),
        ("52-Week Trading Range", "$71.59 – $131.74"),
        ("Market Capitalization", "$12,672.0M ($12.67B)"),
        ("Enterprise Value (EV)", "$15,306.0M ($15.31B)"),
        ("TSM Diluted Shares (Q3 26)", "122.945M"),
        ("WACC / Terminal Growth (g)", "8.79% / 2.50%"),
        ("Bear / Base / Bull Targets", "$103 / $155 / $214"),
        ("Analyst Review Status", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx, (k, v) in enumerate(rbox_data):
        row_b = rbox.rows[idx]
        c0, c1 = row_b.cells[0], row_b.cells[1]
        bg = TOTAL_HEX if idx in (0, 2) else (ZEBRA_HEX if idx % 2 == 1 else "FFFFFF")
        set_cell_bg(c0, bg); set_cell_bg(c1, bg)
        set_cell_margins(c0, top=22, bottom=22, left=40, right=30)
        set_cell_margins(c1, top=22, bottom=22, left=30, right=40)
        p0 = c0.paragraphs[0]; p0.paragraph_format.space_before = Pt(0); p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r0.font.name = "Calibri"; r0.font.size = Pt(7.8); r0.bold = idx in (0, 2)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.bold = idx in (0, 1, 2)
        if idx == 0:
            r1.font.color.rgb = GREEN_RGB
    # Remove default empty first paragraph in left_c
    left_c.paragraphs[0].paragraph_format.space_before = Pt(0)
    left_c.paragraphs[0].paragraph_format.space_after = Pt(0)

    # Right Column: Figure 1 Stock Chart
    rp0 = right_c.paragraphs[0]; rp0.paragraph_format.space_before = Pt(0); rp0.paragraph_format.space_after = Pt(2)
    rpr = rp0.add_run("Figure 1 - GoDaddy (GDDY) 24M Price Performance vs. S&P 500")
    rpr.bold = True; rpr.font.name = "Calibri"; rpr.font.size = Pt(8.2); rpr.font.color.rgb = NAVY_RGB
    rp1 = right_c.add_paragraph(); rp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rp1.paragraph_format.space_before = Pt(0); rp1.paragraph_format.space_after = Pt(1)
    rp1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.40))
    rp2 = right_c.add_paragraph(); rp2.paragraph_format.space_before = Pt(0); rp2.paragraph_format.space_after = Pt(0)
    rps = rp2.add_run("Source: Yahoo Finance (yfinance) daily closes through 2026-11-27; Internal Draft Model.")
    rps.italic = True; rps.font.name = "Calibri"; rps.font.size = Pt(7.0); rps.font.color.rgb = GREY_RGB

    # Section Bar
    sbar = doc.add_table(rows=1, cols=1)
    sbar.alignment = WD_TABLE_ALIGNMENT.CENTER
    sbc = sbar.rows[0].cells[0]
    set_cell_bg(sbc, SUBHDR_HEX); set_cell_margins(sbc, top=32, bottom=32, left=75, right=75)
    sbp = sbc.paragraphs[0]; sbp.paragraph_format.space_before = Pt(0); sbp.paragraph_format.space_after = Pt(0)
    sbr = sbp.add_run("BUY — MISPRICED SMB AI & BUYBACK COMPOUNDER TRADING AT ITS BEAR-CASE VALUATION FLOOR")
    sbr.bold = True; sbr.font.name = "Calibri"; sbr.font.size = Pt(9.5); sbr.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiating Coverage at BUY with a $155.00 12-Month Target (+50.4% Upside).** At $103.07 (down 22% from its 52-week high of $131.74), GoDaddy trades at just 10.9x LTM GAAP EV/EBITDA (8.9x Non-GAAP NEBITDA), 8.7x LTM True Post-SBC P/FCF (11.5% yield), and 11.9x FY2027E GAAP P/E ($8.66 EPS). Our Bear Case ($103.42) — modeling AI website-builder disruption, 2.6% revenue CAGR, and 340 bps of EBIT margin compression — sits directly at spot, creating an asymmetric ~6:1 risk/reward skew ahead of the December 1, 2026 Investor Night.",
        "**GoDaddy Airo® Inflection Validates Agentic AI Monetization.** Applications & Commerce (39.3% of LTM revenue; 46.5% Segment EBITDA margin) grew 10.5% YoY in 9M 2026 to $1,537.3M, powered by GoDaddy Airo® crossing $100M in annualized bookings run rate in Q3 2026 (doubling from $50M in Q2 2026). Paired with the Nov 16, 2026 Airo AI Builder launch, Developer Platform APIs, and Agent Name Service (ANS) integration with Salesforce MuleSoft, GoDaddy is monetizing agentic workflows across its 20.5M-customer base (ARPU $253, +6.8% YoY).",
        "**Irreplaceable Domain Funnel, Negative Working Capital & Relentless Buyback Engine.** Managing ~81M domains (~21% global share) with ~85% annual logo retention (~90% past year 3) and $3,531.8M in deferred revenue float (68.2% of LTM revenue), GoDaddy generates ~28% Post-SBC FCF margins on just 0.6% CapEx intensity. Management repurchased $1.6B in FY2025 and $1.4B YTD through Oct 26, 2026 (shrinking diluted shares 28% over five years from 171.1M to 122.9M), while cutting 9M 2026 GAAP SBC by 11.7% YoY.",
        "**Conservative Modeling Captures Real Risks: SBC Expensed & Cash Tax Shield Normalized.** Unlike pre-SBC Non-GAAP valuations, our DCF strictly expenses 100% of SBC (~$282M–$285M/yr) and normalizes effective cash taxes from 5.0% (FY26E) to 23.5% (FY30E) as GoDaddy's $845.7M DTA amortizes, while factoring in `.co`/`.us` registry contract runoff and 2027–2029 debt refinancing ($2.81B maturities). Even on this conservative footing, Post-SBC DCF ($173.02 Perpetuity / $139.92 Exit) and Trading Comps ($137.46–$143.12) firmly anchor our $155.00 Target.",
    ]
    for btxt in p1_bullets:
        add_bullet_p(doc, btxt, glyph="■", font_size=8.4)

    # Bottom Page 1 Summary Financial & Valuation Table (FY23A–FY27E)
    p1_cols = [4, 5, 6, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E
    p1_hdrs = ["Summary Metrics ($M, exc. per share)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E"]
    cur_px = float(ws_d["C8"].value)
    cur_ev = float(ws_d["C20"].value)
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_usd(ws_is.cell(5, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(6, c).value) for c in p1_cols],
        ["Gross Margin excl. D&A (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in p1_cols],
        ["GAAP Operating Income — EBIT ($M)"] + [fmt_usd(ws_is.cell(18, c).value) for c in p1_cols],
        ["Normalized EBITDA — NEBITDA ($M, Non-GAAP)"] + [fmt_usd(ws_is.cell(30, c).value) for c in p1_cols],
        ["  NEBITDA Margin (%)"] + [fmt_pct(ws_is.cell(31, c).value) for c in p1_cols],
        ["True Post-SBC Levered FCF ($M)"] + [fmt_usd(ws_cf.cell(39, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(40, c).value) for c in p1_cols],
        ["EV / Revenue (x) | EV / GAAP EBITDA (x)"] + [f"{cur_ev/ws_is.cell(5,c).value:.1f}x / {cur_ev/ws_is.cell(32,c).value:.1f}x" for c in p1_cols],
        ["P/E (GAAP, x) | EV / NEBITDA (Non-GAAP, x)"] + [f"{cur_px/ws_is.cell(40,c).value:.1f}x / {cur_ev/ws_is.cell(30,c).value:.1f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        source="GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model [ASSUMPTION] for FY26E–FY27E. Multiples at $103.07 spot / $15,306.0M EV.",
        bold_rows={0, 3, 6, 7}, highlight_rows={7}, font_size=7.6
    )

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "TABLE OF CONTENTS", level=1)
    p_toc_note = doc.add_paragraph()
    r_tn = p_toc_note.add_run("Document Navigation (Automated Word TOC Field — Updated Upon Rendering)")
    r_tn.italic = True; r_tn.font.size = Pt(8.5); r_tn.font.color.rgb = GREY_RGB
    p_toc = doc.add_paragraph()
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"; r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-3" \\h \\z \\u')

    add_styled_table(
        doc,
        ["Report Section", "Key Coverage Scope & Analytical Deliverables"],
        [
            ["Page 1 — Initiating Coverage Tearsheet", "Standardized BUY rating, $155.00 12M Target (+50.4%), Figure 1 stock chart, 4 thesis bullets, financial snapshot"],
            ["Section 1 — Investment Thesis & Key Risks", "4 quantified thesis pillars, cohort & SBC discipline visuals, 12 balanced risks across 4 categories & kill criteria"],
            ["Section 2 — Company 101 & Industry Deep-Dive", "Full Task 1 company overview, 1997–2026 history, 4 DEF 14A executive bios, products, GTM, TAM & 10-peer landscape"],
            ["Section 3 — Financial Analysis & Scenarios", "FY21A–FY30E Revenue/Segment Model, GAAP IS, Cash Flow & Post-SBC FCF, BS/Credit, DTA/Debt, Bear/Base/Bull cases"],
            ["Section 4 — Multi-Methodology Valuation", "Gross-Cap WACC (8.79%), Post-SBC DCF ($173.02 Perp / $139.92 Exit), 5x5 Sensitivity, 10-Peer Comps, SQSP M&A, Football Field"],
            ["Appendices A, B & C", "Extended 10-year model tables, hyperlinked primary SEC/market sources, mandatory Disclosures & Analyst Sign-Off"],
        ],
        title="Coverage Report Architecture Summary",
        source="Internal Draft Initiation Package (GDDY_Financial_Model_2026-11-30.xlsx; 24 Verified 300 DPI Charts).",
        font_size=8.3,
    )

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY RISKS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "1. INVESTMENT THESIS & KEY RISKS", level=1)

    add_section_heading(doc, "1.1 Core Investment Thesis (BUY | $155.00 Target | +50.4% Upside)", level=2)
    add_body_p(
        doc,
        "We initiate coverage of GoDaddy Inc. (NYSE: GDDY) with a **BUY** rating and a **12-Month Target Price of $155.00**, offering **+50.4% upside** from the November 27, 2026 closing price of **$103.07**. Over the past twelve months, GDDY shares have pulled back ~22% from their 52-week high ($131.74) amid broad software multiple compression, investor fear that standalone generative AI 'vibe coding' tools will disintermediate DIY website builders, and headline noise around sovereign ccTLD registry contract losses (`.co` in October 2025 and `.us` in October 2026). We believe this sell-off has created a rare institutional mispricing: at **10.9x LTM GAAP EV/EBITDA**, **8.9x Non-GAAP NEBITDA**, **8.7x LTM True Post-SBC P/FCF (11.5% yield)**, and **11.9x FY2027E GAAP P/E**, GoDaddy trades directly at our **Bear Case valuation floor ($103.42)** despite accelerating operating margins, surging Airo monetization, and one of the most aggressive value-accretive share-repurchase programs in the S&P 500."
    )
    thesis_pillars = [
        "**Pillar 1 — Irreplaceable Domain Funnel & Negative Working Capital Cash Engine:** GoDaddy manages ~81 million domain names (~21% of the ~387M global domain base per FY2025 Form 10-K) and serves 20.5 million paying customers, 94% of whom entered via a domain purchase. Because domains, DNS, and business email are mission-critical plumbing, annual customer retention holds rock-steady at ~85% (~90% for >3-year cohorts; >89% of FY2025 revenue from prior-year customers). Multi-year upfront billing creates **$3,531.8M in Deferred Revenue float** (68.2% of LTM revenue), fueling negative working capital inflows alongside ultra-low **0.6% CapEx intensity** (~$30M FY2026E).",
        "**Pillar 2 — High-Margin A&C Mix Shift & GoDaddy Airo® Agentic Monetization Inflection:** Applications & Commerce (39.3% of LTM revenue; 46.5% LTM Segment EBITDA margin vs. 33.5% for Core) grew 10.5% YoY in 9M 2026 to $1,537.3M and expanded Segment EBITDA margin +160 bps YoY to 46.3% (46.9% in Q3 2026). Crucially, **GoDaddy Airo® exceeded $100M in annualized bookings run rate in Q3 2026** — more than doubling from $50M in Q2 2026 — and began contributing incrementally to consolidated bookings growth. Combined with the November 16, 2026 **Airo AI Builder** ('vibe coding' for SMB sites and apps), agent-friendly **Developer Platform APIs**, and **Agent Name Service (ANS)** integrated with Salesforce MuleSoft, GoDaddy is turning generative AI from a perceived threat into an ARPU-expansion engine ($187 in FY21A -> $253 in Q3 26 -> $299 projected by FY30E).",
        "**Pillar 3 — Disciplined Per-Share Compounding With Shrinking SBC Dilution:** Since FY2021, GoDaddy has retired ~28% of its diluted share count (171.1M in FY21A -> 122.9M at Q3 2026), repurchasing $1,601.9M in FY2025 and **$1.4 billion YTD through October 26, 2026** (a 12% gross diluted share reduction in ten months!). Equally important, management demonstrated tangible SBC discipline in 2026, cutting GAAP equity-based compensation by **11.7% YoY in 9M 2026** ($212.8M vs. $241.0M; 5.0% of revenue in Q3 2026). Combined with the roll-off of finite-lived intangible amortization ($199.6M D&A in FY21A -> $68.2M FY26E), GAAP Diluted EPS is poised to compound at **+15.4% CAGR** from $6.22 (FY25A) to **$12.72 by FY30E** [ASSUMPTION].",
        "**Pillar 4 — Asymmetric 6:1 Risk/Reward Ahead of December 1, 2026 Investor Night:** Our conservative Base Case models just **5.08% 5-year revenue CAGR** (A&C tapering from 10.0% to 7.5%; Core slowing to 2.2%), strictly expenses 100% of SBC inside GAAP EBIT and DCF UFCF, and steps cash taxes up from 5.0% to 23.5% as DTAs amortize — yet still delivers **$155.00** (+50.4% upside) vs. a **$103.42 Bear Case** (-0.1%) and **$213.68 Bull Case** (+107.6%).",
    ]
    for tp in thesis_pillars:
        add_bullet_p(doc, tp, glyph="■")

    add_chart(doc, "chart_09_2017_cohort_economics.png", "Figure 9 - Disclosed 2017 Customer Cohort Economics & Retention Moat", "GoDaddy FY2025 Form 10-K (p. 62, Customer Composition & 2017 Cohort Disclosure).", width_in=5.9)
    add_chart(doc, "chart_12_fcf_reconciliation_postsbc.png", "Figure 12 - Management Non-GAAP FCF vs. True Post-SBC Levered FCF & SBC % of Revenue", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q/8-K; Internal Draft Model (Cash Flow Statement tab).", width_in=5.9)
    add_chart(doc, "chart_13_buybacks_and_share_count.png", "Figure 13 - Aggressive Share Buybacks ($M) & Diluted Share Count Compounding", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 8-K; Internal Draft Model.", width_in=5.9)

    add_section_heading(doc, "1.2 Balanced Risk Assessment, Disconfirming Evidence & Kill Criteria", level=2)
    add_body_p(
        doc,
        "Maintaining strict analytical objectivity, investors must weigh real fundamental headwinds that explain GDDY's depressed multiple: (1) A&C YoY revenue growth decelerated from 14.3% in FY2025 to 10.5% in 9M 2026 and 9.0% in Q3 2026; (2) GoDaddy lost back-end registry operator contracts for both `.co` (Oct 2025) and `.us` (Oct 2026, effective post-Aug 2027); (3) $2.81B of debt matures in 2027–2029 alongside low-rate interest rate swaps expiring in August 2027; and (4) cash taxes will step up materially from ~$30M in FY2026E toward ~$423M by FY2030E as GoDaddy's $845.7M DTA burns down. Our full 12-risk assessment across Company-Specific, Industry/Market, Financial, and Macroeconomic categories is detailed below (reused verbatim from Task 1)."
    )
    if "9. RISK ASSESSMENT" in task1_secs:
        render_md_lines(doc, task1_secs["9. RISK ASSESSMENT"])

    add_body_p(
        doc,
        "**Thesis Kill Criteria (Downgrade Triggers):** We would reconsider our BUY rating if: (1) A&C YoY revenue growth drops below **6.0%** for two consecutive quarters alongside stalling Airo bookings; (2) annual customer retention declines below **82%** or ARPU stalls YoY; or (3) management pivots away from buybacks toward large dilutive M&A lifting Net Debt / NEBITDA above **3.5x**, or allows GAAP SBC to rebound above **7.0%** of revenue."
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 & INDUSTRY LANDSCAPE (TASK 1 PROSE VERBATIM!)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "2. COMPANY OVERVIEW, STRATEGY & INDUSTRY LANDSCAPE (COMPANY 101)", level=1)

    sec_map = [
        ("1. COMPANY OVERVIEW", "2.1 Company Overview & Business Model", [("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Reportable Segment & Product Line (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K Note 2, Q3 2026 10-Q; Internal Draft Model."), ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography: United States vs. International (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 8-K; Internal Draft Model.")]),
        ("2. COMPANY HISTORY", "2.2 Company History & Strategic Transformation", [("chart_06_company_milestones_timeline.png", "Figure 6 - GoDaddy Strategic Transformation Timeline (1997–2026)", "GoDaddy SEC Filings (FY2015–FY2025 10-Ks, Q3 2026 8-K, GoDaddy Newsroom).")]),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "2.3 Management Team & Corporate Governance", []),
        ("4. PRODUCTS & SERVICES", "2.4 Products, Technology & GoDaddy Airo®", [("chart_07_bookings_arr_deferred_rev.png", "Figure 7 - Bookings, ARR & Negative-Working-Capital Deferred Revenue Float", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q/8-K; Internal Draft Model.")]),
        ("5. CUSTOMERS & GO-TO-MARKET", "2.5 Customers, Cohort Retention & Go-to-Market", [("chart_08_arpu_and_customers.png", "Figure 8 - Total Customers (M) vs. ARPU Expansion Trajectory (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 8-K; Internal Draft Model.")]),
        ("6. INDUSTRY OVERVIEW", "2.6 Industry Overview & Secular Trends", [("chart_17_global_domain_share.png", "Figure 17 - Global Domain Name Market Share (~387M Total Domains Worldwide, YE2025)", "GoDaddy FY2025 Form 10-K (p. 9) citing VeriSign Domain Name Industry Brief.")]),
        ("7. COMPETITIVE LANDSCAPE", "2.7 Competitive Landscape & Moat Analysis", [("chart_16_competitive_positioning_matrix.png", "Figure 16 - Competitive Positioning Matrix: SMB Ecosystem Breadth vs. Infrastructure Scale", "Company SEC Filings, yfinance Market Caps (2026-11-27), Internal Qualitative Assessment [ASSUMPTION].")]),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "2.8 Market Opportunity (TAM / SAM / SOM)", [("chart_15_tam_sam_som_opportunity.png", "Figure 15 - Global SMB Digital Presence & Commerce TAM vs. GoDaddy SAM", "VeriSign DNIB, World Bank MSME data, Internal Draft Market Sizing [ASSUMPTION].")]),
    ]
    for md_key, heading_txt, charts_after in sec_map:
        add_section_heading(doc, heading_txt, level=2)
        if md_key in task1_secs:
            render_md_lines(doc, task1_secs[md_key])
        for cf_name, cap_txt, src_txt in charts_after:
            add_chart(doc, cf_name, cap_txt, src_txt, width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "3. FINANCIAL ANALYSIS, PROJECTIONS & SCENARIO MODELING", level=1)

    add_section_heading(doc, "3.1 Historical Operating Performance & Margin Inflection (FY2021A–LTM Q3 2026)", level=2)
    add_body_p(
        doc,
        "Between FY2021 and LTM Q3 2026, GoDaddy executed one of the cleanest profitability turnarounds in mid-to-large-cap software. Consolidated revenue grew steadily from **$3,815.7M (FY2021A)** to **$4,951.1M (FY2025A)** (+6.7% 4-year CAGR) and **$5,180.6M (LTM Q3 2026)**, anchored by Applications & Commerce scaling from 29.6% of total revenue ($1,128.3M) to **39.3% ($2,035.0M)**. More impressively, structural cost discipline following Starboard Value's engagement — reducing Marketing & Advertising from 13.2% to 7.0% of revenue, Customer Care from 8.0% to 5.6%, and G&A from 9.1% to 7.3%, combined with finite-lived acquired intangibles largely finishing amortization ($199.6M D&A in FY21A -> $77.0M LTM Q3 26) — drove **GAAP Operating Income (EBIT) up 3.5x** from $382.1M (10.0% margin) to **$1,332.5M (25.7% margin; 27.0% in Q3 2026)**! Over the same span, Normalized EBITDA expanded from $866.7M (22.7% margin) to **$1,728.1M (33.4% margin)**, while True Post-SBC Levered Free Cash Flow more than doubled from $570.3M (14.9% margin) to **$1,454.2M (28.1% margin)**."
    )
    add_chart(doc, "chart_02_revenue_and_growth.png", "Figure 2 - Consolidated Revenue ($M) & YoY Growth Rate (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model [ASSUMPTION].", width_in=5.85)
    add_chart(doc, "chart_05_segment_ebitda_margins.png", "Figure 5 - Segment EBITDA Margins vs. Consolidated NEBITDA & GAAP EBIT Margins", "GoDaddy FY2023 & FY2025 10-K Note 17, Q3 2026 10-Q Note 14; Internal Draft Model.", width_in=5.85)

    # Extracted Excel Table: Revenue Model & Segment KPIs (FY23A–FY30E)
    fin_cols = [4, 5, 6, 7, 8, 9, 10, 11, 12]  # FY23A..FY25A, LTM, FY26E..FY30E
    fin_hdrs = ["Revenue & Segment KPIs ($M)"] + [ws_rev.cell(4, c).value for c in fin_cols]
    rev_tbl_rows = [
        ["Applications & Commerce (A&C)"] + [fmt_usd(ws_rev.cell(6, c).value) for c in fin_cols],
        ["  A&C YoY Growth (%)"] + [fmt_pct(ws_rev.cell(7, c).value) for c in fin_cols],
        ["Core Platform: Domains"] + [fmt_usd(ws_rev.cell(8, c).value) for c in fin_cols],
        ["Core Platform: Other (Hosting/Sec)"] + [fmt_usd(ws_rev.cell(9, c).value) for c in fin_cols],
        ["Core Platform Total Revenue"] + [fmt_usd(ws_rev.cell(10, c).value) for c in fin_cols],
        ["Total Consolidated Revenue"] + [fmt_usd(ws_rev.cell(12, c).value) for c in fin_cols],
        ["  Total YoY Growth (%)"] + [fmt_pct(ws_rev.cell(13, c).value) for c in fin_cols],
        ["United States Revenue"] + [fmt_usd(ws_rev.cell(28, c).value) for c in fin_cols],
        ["International Revenue"] + [fmt_usd(ws_rev.cell(29, c).value) for c in fin_cols],
        ["A&C Segment EBITDA Margin (%)"] + [fmt_pct(ws_rev.cell(19, c).value) for c in fin_cols],
        ["Core Segment EBITDA Margin (%)"] + [fmt_pct(ws_rev.cell(21, c).value) for c in fin_cols],
        ["Total Bookings ($M)"] + [fmt_usd(ws_rev.cell(37, c).value) for c in fin_cols],
        ["Annualized Recurring Revenue ($M)"] + [fmt_usd(ws_rev.cell(40, c).value) for c in fin_cols],
        ["Total Customers (M) / ARPU ($)"] + [f"{ws_rev.cell(42,c).value:.2f} / ${ws_rev.cell(43,c).value:.0f}" for c in fin_cols],
        ["Total Deferred Revenue ($M)"] + [fmt_usd(ws_rev.cell(46, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, rev_tbl_rows,
        title="Table 1 - Segment Revenue, Geography & SaaS Unit Economics (FY2023A–FY2030E)",
        source="GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q/8-K; Internal Draft Model (Revenue Model tab) [ASSUMPTION] for FY26E–FY30E.",
        bold_rows={0, 4, 5, 11, 12, 14}, highlight_rows={5}, font_size=7.0,
    )

    add_section_heading(doc, "3.2 Base Case Projection Assumptions (FY2026E–FY2030E) [ASSUMPTION]", level=2)
    proj_bullets = [
        "**FY2026E Guidance Alignment:** Anchored squarely on 9M 2026 actuals ($3,906.7M revenue, $1,015.5M EBIT, $1,296.9M NEBITDA, $1,397.9M Mgmt FCF) and management's October 29, 2026 outlook (high end of $5,215M–$5,255M revenue, ~10% A&C, ~4% Core, >33% NEBITDA margin, ~$1.8B Mgmt FCF, ~$30M CapEx). Our Base Case projects FY2026E revenue of **$5,248.9M (+6.0%)**, NEBITDA of **$1,752.9M (33.4% margin)**, Management FCF of **$1,743.0M**, and True Post-SBC FCF of **$1,443.8M**.",
        "**Top-Line Trajectory (5.08% FY25A–FY30E CAGR -> $6,341.7M):** Rather than extrapolating hyper-bullish AI assumptions, we conservatively taper **A&C revenue growth** from **10.0% (FY26E) -> 9.0% (FY27E) -> 8.5% -> 8.0% -> 7.5% (FY30E)** as Airo ($100M+ run rate) and GoDaddy Payments offset legacy maturity. **Core: Domains** tapers from **5.2% (FY26E) -> 4.0% -> 3.5% -> 3.0% -> 2.8% (FY30E)** reflecting `.co`/`.us` registry runoff cushioned by `.ai`/ICANN gTLD demand and disciplined pricing, while **Core: Other** stabilizes from -1.5% to 0.0%. International share rises gradually from 32.9% to 34.0%, and ARPU compounds from $253 to **$299** on ~0.5%–1.0% annual customer growth.",
        "**Operating Leverage & SBC Discipline (+210 bps GAAP EBIT Margin Expansion):** We model measured GAAP Operating Margin expansion from **26.3% (FY26E) to 28.4% (FY30E)** (+560 bps vs. FY25A 22.8%, with ~110 bps from finite-intangible D&A roll-off already realized in 9M 2026). Cost of Revenue (excl. D&A) improves 60 bps (36.4% -> 35.8%) on A&C software mix shift; T&D moderates modestly (16.2% -> 15.7%) to allow sustained AI/Airo R&D reinvestment; Customer Care leverages AI Guide automation (5.5% -> 5.1%); and GAAP SBC declines steadily from **5.4% (FY26E) to 4.5% (FY30E)** ($283M–$285M/yr, strictly expensed inside functional OpEx).",
        "**Cash Flow Quality, DTA Burn-Down & Debt Refinancing:** CapEx holds at **0.6% of revenue** ($31.5M–$38.1M) reflecting GoDaddy's asset-light AWS architecture. Deferred Revenue holds steady at **67.6% of revenue** (avoiding inflated terminal WC assumptions), generating ~$161M–$163M/yr of recurring working-capital cash inflows. Crucially, effective cash taxes step up from **5.0% (FY26E) to 23.5% (FY30E)** as DTAs decline from $1,052.6M (YE25) to $570.8M (FY30E), while effective interest rates step up from 4.00% to 5.25% to reflect 2027–2029 debt/swap refinancings. Annual share repurchases of **$1,250M–$1,550M/yr** shrink weighted-average diluted shares from 140.6M (FY25A) to **102.3M by FY30E**, driving **+15.4% GAAP Diluted EPS CAGR** ($6.22 -> $12.72).",
    ]
    for pb in proj_bullets:
        add_bullet_p(doc, pb, glyph="•")

    add_chart(doc, "chart_10_gross_and_operating_margins.png", "Figure 10 - GAAP Profitability Margin Expansion (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model.", width_in=5.85)
    add_chart(doc, "chart_11_opex_leverage_breakdown.png", "Figure 11 - Structural Operating Expense Leverage & D&A Roll-Off (% of Revenue)", "GoDaddy FY2023 & FY2025 10-K; Internal Draft Model (Income Statement tab).", width_in=5.85)

    # Full GAAP Income Statement Table (FY23A–FY30E)
    is_hdrs = ["Income Statement ($M, exc. EPS)"] + [ws_is.cell(4, c).value for c in fin_cols]
    is_tbl_rows = [
        ["Total Revenue"] + [fmt_usd(ws_is.cell(5, c).value) for c in fin_cols],
        ["Cost of Revenue (excl. D&A)"] + [fmt_usd(ws_is.cell(7, c).value) for c in fin_cols],
        ["Gross Profit (excl. D&A)"] + [fmt_usd(ws_is.cell(8, c).value) for c in fin_cols],
        ["  Gross Margin (%)"] + [fmt_pct(ws_is.cell(9, c).value) for c in fin_cols],
        ["Technology & Development"] + [fmt_usd(ws_is.cell(10, c).value) for c in fin_cols],
        ["Marketing & Advertising"] + [fmt_usd(ws_is.cell(11, c).value) for c in fin_cols],
        ["Customer Care"] + [fmt_usd(ws_is.cell(12, c).value) for c in fin_cols],
        ["General & Administrative"] + [fmt_usd(ws_is.cell(13, c).value) for c in fin_cols],
        ["Restructuring & Other"] + [fmt_usd(ws_is.cell(14, c).value) for c in fin_cols],
        ["Depreciation & Amortization"] + [fmt_usd(ws_is.cell(15, c).value) for c in fin_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_usd(ws_is.cell(18, c).value) for c in fin_cols],
        ["  GAAP Operating Margin (%)"] + [fmt_pct(ws_is.cell(19, c).value) for c in fin_cols],
        ["Interest & Other Income/(Exp), Net"] + [fmt_usd((ws_is.cell(20, c).value or 0)+(ws_is.cell(21, c).value or 0)+(ws_is.cell(22, c).value or 0)) for c in fin_cols],
        ["Income Tax Expense / (Benefit)"] + [fmt_usd(ws_is.cell(24, c).value) for c in fin_cols],
        ["Net Income (Attributable to GDDY)"] + [fmt_usd(ws_is.cell(28, c).value) for c in fin_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_usd(ws_is.cell(32, c).value) for c in fin_cols],
        ["Normalized EBITDA (Non-GAAP)"] + [fmt_usd(ws_is.cell(30, c).value) for c in fin_cols],
        ["Memo: Stock-Based Comp (Embedded)"] + [fmt_usd(ws_is.cell(34, c).value) for c in fin_cols],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{ws_is.cell(38, c).value:.1f}" for c in fin_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(40, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_tbl_rows,
        title="Table 2 - Consolidated GAAP Income Statement & Non-GAAP EBITDA Reconciliation (FY2023A–FY2030E)",
        source="GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model (Income Statement tab) [ASSUMPTION] for FY26E–FY30E.",
        bold_rows={0, 2, 10, 14, 15, 16, 19}, highlight_rows={10, 19}, font_size=6.8,
    )

    add_chart(doc, "chart_20_diluted_eps_compounding.png", "Figure 20 - GAAP Diluted EPS Compounding Trajectory (FY2021A–FY2030E)", "GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model.", width_in=5.85)

    # Cash Flow & Balance Sheet Summary Table (FY23A–FY30E)
    cf_hdrs = ["Cash Flow & Balance Sheet ($M)"] + [ws_cf.cell(4, c).value for c in fin_cols]
    cf_tbl_rows = [
        ["Operating Cash Flow (CFO)"] + [fmt_usd(ws_cf.cell(16, c).value) for c in fin_cols],
        ["Capital Expenditures (CapEx)"] + [fmt_usd(ws_cf.cell(19, c).value) for c in fin_cols],
        ["GAAP Levered FCF (CFO - CapEx)"] + [fmt_usd(ws_cf.cell(33, c).value) for c in fin_cols],
        ["Management Non-GAAP FCF (Pre-SBC)"] + [fmt_usd(ws_cf.cell(36, c).value) for c in fin_cols],
        ["True Post-SBC Levered FCF"] + [fmt_usd(ws_cf.cell(39, c).value) for c in fin_cols],
        ["  True Post-SBC FCF Margin (%)"] + [fmt_pct(ws_cf.cell(40, c).value) for c in fin_cols],
        ["Share Repurchases (Class A)"] + [fmt_usd(ws_cf.cell(24, c).value) for c in fin_cols],
        ["Ending Cash & Equivalents (BS)"] + [fmt_usd(ws_bs.cell(6, c).value) for c in fin_cols],
        ["Deferred Tax Assets (BS)"] + [fmt_usd(ws_bs.cell(18, c).value) for c in fin_cols],
        ["Total Carrying Debt (BS)"] + [fmt_usd(ws_bs.cell(48, c).value) for c in fin_cols],
        ["Net Debt (Carrying - Cash)"] + [fmt_usd(ws_bs.cell(49, c).value) for c in fin_cols],
        ["Total Stockholders' Equity (Deficit)"] + [fmt_usd(ws_bs.cell(43, c).value) for c in fin_cols],
        ["Net Debt / NEBITDA (x)"] + [fmt_mult(ws_bs.cell(51, c).value) for c in fin_cols],
        ["Balance Sheet Check (A - L - E)"] + [fmt_usd(ws_bs.cell(45, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_tbl_rows,
        title="Table 3 - Cash Flow Reconciliation, Capital Allocation & Balance Sheet Highlights (FY2023A–FY2030E)",
        source="GoDaddy FY2023 & FY2025 10-K, Q3 2026 10-Q; Internal Draft Model (Cash Flow & Balance Sheet tabs). Negative book equity reflects retired buybacks.",
        bold_rows={0, 3, 4, 7, 10, 12, 13}, highlight_rows={4, 13}, font_size=6.8,
    )

    add_chart(doc, "chart_18_debt_maturity_and_leverage.png", "Figure 18 - Principal Debt Maturity Wall & Net Leverage Trajectory", "GoDaddy FY2025 10-K Note 9, Q3 2026 10-Q; Internal Draft Model.", width_in=5.9)
    add_chart(doc, "chart_19_dta_and_cash_tax_normalization.png", "Figure 19 - Deferred Tax Asset Shield Burn-Down & Cash Tax Rate Normalization", "GoDaddy FY2025 10-K Note 15, Q3 2026 10-Q; Internal Draft Model.", width_in=5.85)

    add_section_heading(doc, "3.3 Scenario Analysis: Bear, Base & Bull Cases (Single Workbook Case Switch)", level=2)
    add_body_p(
        doc,
        "To stress-test our investment thesis across divergent AI and macroeconomic regimes, our workbook embeds a single live `Case` selector (`1=Bear, 2=Base, 3=Bull`) driving every segment, OpEx, buyback, and terminal valuation tab simultaneously (zero BS or CF imbalances across all three cases):"
    )
    add_bullet_p(doc, "**Bear Case (20% Probability | Blended Target $103.42 / -0.1% vs. Spot):** Standalone generative AI coding tools and Wix/Shopify intensify SMB competition, slowing A&C growth from 8.5% (FY26E) to 3.5% (FY30E) while `.co`/`.us` losses push Core Domains to 1.0% growth (2.59% consolidated 5Y CAGR to $5,625.4M). Higher marketing/R&D defense compresses GAAP EBIT margin to 22.9% ($1,288.2M) and FY30E Post-SBC UFCF to $1,038.6M; terminal `g` drops to 2.00% and exit multiple to 9.0x. Crucially, even this severe Bear scenario supports **$103.42/share** — matching today's market price!", glyph="•")
    add_bullet_p(doc, "**Base Case (60% Probability | Blended Target $154.68 -> $155.00 / +50.4%):** Airo scales cleanly alongside steady commerce GPV and stable 85.5% retention, delivering 5.08% consolidated CAGR ($6,341.7M FY30E), 28.4% GAAP EBIT margin ($1,801.0M), $1,579.0M FY30E Post-SBC UFCF, and $12.72 FY30E GAAP Diluted EPS at 8.79% WACC, 2.50% terminal `g`, and 11.0x exit GAAP EBITDA.", glyph="•")
    add_bullet_p(doc, "**Bull Case (20% Probability | Blended Target $213.68 / +107.6%):** Airo AI Builder and Developer Platform APIs spark an agentic SMB upsell cycle pushing A&C back to 11%–13% growth while ICANN's 2026 New gTLD round lifts Core Domains to 4%–5% (7.01% consolidated CAGR to $6,946.4M). Internal AI engineering/care automation expands GAAP EBIT margin to 34.7% ($2,410.4M) and FY30E UFCF to $2,168.0M, unlocking $213.68/share at 3.00% `g` and 13.0x exit EBITDA.", glyph="•")

    add_chart(doc, "chart_14_scenario_revenue_and_ebit.png", "Figure 14 - Bear / Base / Bull Scenario Operating & Valuation Outcomes", "Internal Draft Model (Scenarios & Valuation Summary tabs) [ASSUMPTION].", width_in=5.9)

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "4. VALUATION ANALYSIS & 12-MONTH PRICE TARGET", level=1)

    add_section_heading(doc, "4.1 WACC Build & Strictly Post-SBC Discounted Cash Flow (DCF)", level=2)
    add_body_p(
        doc,
        "We anchor our intrinsic valuation on a 3-tranche **gross-capitalization WACC of 8.79%** (Equity Weight 76.9% at $12,672.0M Market Cap; Gross Principal Debt Weight 23.1% at $3,810.7M; Preferred $0.0M; NCI $0.0M). Cost of Equity (`10.12%`) applies CAPM with the live November 27, 2026 US 10-Year Treasury yield (`Rf = 4.94%`), 5-year monthly `yfinance` beta (`0.941`), and institutional US ERP (`5.50%`). After-Tax Cost of Debt (`4.37%`) applies a `5.75%` pre-tax refinancing rate across GoDaddy's BB+ debt stack at a `24.0%` marginal tax rate."
    )

    # WACC Table extracted from WACC tab
    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX, 2026-11-27)", "4.94%", "yfinance ^TNX close 2026-11-27 (4.936%)"],
        ["5-Year Monthly Levered Equity Beta", "0.941", "yfinance 5Y monthly beta vs. S&P 500"],
        ["Equity Risk Premium (ERP)", "5.50%", "Institutional US ERP [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Rf + Beta x ERP)", "10.12%", "Weight: 76.88% ($12,672.0M Market Cap)"],
        ["Pre-Tax Cost of Debt / Marginal Tax Rate", "5.75% / 24.0%", "Market BB+ refinancing yield [ASSUMPTION]"],
        ["After-Tax Cost of Debt (Kd x (1 - T))", "4.37%", "Weight: 23.12% ($3,810.7M Principal Debt)"],
        ["Weighted Average Cost of Capital (WACC)", "8.79%", "Gross-Cap Weights Sum = 100.00% (No Pref/NCI)"],
    ]
    add_styled_table(
        doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
        title="Table 4 - Gross-Capitalization WACC Build (as of 2026-11-27)",
        source="Internal Draft Model (WACC tab), Yahoo Finance (yfinance), Q3 2026 Form 8-K.",
        bold_rows={3, 5, 6}, highlight_rows={6}, font_size=8.0,
    )

    # DCF Explicit UFCF + Bridge Table extracted from DCF tab
    dcf_cols = [2, 3, 4, 5, 6, 7]  # FY25A..FY30E
    dcf_hdrs = ["Post-SBC DCF Schedule ($M)"] + [ws_d.cell(27, c).value for c in dcf_cols]
    dcf_rows = [
        ["Total Revenue"] + [fmt_usd(ws_d.cell(28, c).value) for c in dcf_cols],
        ["GAAP Operating Income (EBIT — SBC Expensed)"] + [fmt_usd(ws_d.cell(30, c).value) for c in dcf_cols],
        ["Effective Cash Tax Rate (DTA Normalization)"] + [fmt_pct(ws_d.cell(32, c).value) for c in dcf_cols],
        ["NOPAT (Post-SBC)"] + [fmt_usd(ws_d.cell(34, c).value) for c in dcf_cols],
        ["Plus: D&A | Less: CapEx"] + [f"{ws_d.cell(35,c).value:.1f} / ({abs(ws_d.cell(36,c).value):.1f})" for c in dcf_cols],
        ["Plus: Net Working Capital Inflow (Def Rev Float)"] + [fmt_usd(ws_d.cell(37, c).value) for c in dcf_cols],
        ["Unlevered Free Cash Flow (UFCF — Post-SBC)"] + [fmt_usd(ws_d.cell(38, c).value) for c in dcf_cols],
        ["Mid-Year Discount Period (t - 0.5)"] + ["—" if c == 2 else f"{ws_d.cell(42,c).value:.1f}" for c in dcf_cols],
        ["Present Value of Explicit UFCF (at 8.79% WACC)"] + ["—" if c == 2 else fmt_usd(ws_d.cell(44, c).value) for c in dcf_cols],
    ]
    add_styled_table(
        doc, dcf_hdrs, dcf_rows,
        title="Table 5 - 5-Year Strictly Post-SBC Unlevered Free Cash Flow Projections (Base Case)",
        source="Internal Draft Model (DCF tab rows 28–44) [ASSUMPTION]. SBC (~$282M–$285M/yr) strictly expensed in EBIT.",
        bold_rows={1, 3, 6, 8}, highlight_rows={6, 8}, font_size=7.6,
    )

    add_body_p(
        doc,
        "Discounting explicit UFCFs at mid-year (`t = 0.5..4.5`) yields **$6,284.2M**. Under our primary **Perpetuity Growth** methodology (`g = 2.50%`, discounted consistently at mid-year `N - 0.5 = 4.5`), PV of Terminal Value is **$17,622.3M** (**73.7% of Implied EV** — modestly above the 50%–70% mature-company diagnostic band due to GoDaddy's long-duration recurring subscription cash flows; we explicitly disclose this concentration without artificially tuning WACC or `g` and cross-check directly via Exit Multiple TV and Trading Comps). Implied EV of **$23,906.5M**, less **$3,810.7M** gross principal debt (operating leases excluded per ASC 842), plus **$1,119.8M** cash and **$56.9M** private equity investments (Q3 2026 Note 2), equals **$21,272.5M Implied Equity Value**, or **$173.02/share** across **122.945M** TSM diluted shares (+67.9% upside). Cross-checking via our strict end-of-year (`N = 5.0`) **Exit Multiple DCF** (`11.0x` FY30E GAAP EBITDA = `$20,648.1M` undiscounted TV -> `$13,551.9M` PV TV, `68.3%` of EV) yields **$139.92/share** (+35.8% upside, implying a conservative `1.46%` perpetuity growth rate)."
    )

    add_chart(doc, "chart_29_dcf_value_bridge_waterfall.png", "Figure 22 - Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($M)", "Internal Draft Model (DCF tab rows 49–63; WACC 8.79%, Terminal g 2.50%).", width_in=5.85)
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 21 - Post-SBC DCF Sensitivity Heatmap ($/share): WACC vs. Terminal Growth (g)", "Internal Draft Model (DCF tab rows 71–76, live SUMPRODUCT formulas; Spot $103.07).", width_in=5.5)

    # 5x5 Sensitivity Table extracted from DCF tab
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{ws_d.cell(71, c).value*100:.2f}%" for c in range(3, 8)]
    sens_rows = []
    for r in range(72, 77):
        sens_rows.append([f"{ws_d.cell(r, 2).value*100:.2f}%"] + [fmt_px(ws_d.cell(r, c).value) for c in range(3, 8)])
    add_styled_table(
        doc, sens_hdrs, sens_rows,
        title="Table 6 - Live 5x5 DCF Sensitivity Matrix ($/share): WACC vs. Terminal Growth Rate (Base: $173.02)",
        source="Internal Draft Model (DCF tab rows 71–76). Even the most punitive corner (9.79% WACC / 1.50% g) yields $131.95 (+28.0% above spot).",
        bold_rows={2}, highlight_rows={2}, font_size=8.0,
    )

    add_section_heading(doc, "4.2 Comparable Companies Analysis & Precedent M&A Cross-Check", level=2)
    add_body_p(
        doc,
        "We benchmark GoDaddy against **10 live public peers** as of November 27, 2026 (`VRSN`, `WIX`, `SHOP`, `XYZ`, `INTU`, `GTLB`, `AKAM`, `NET`, `DBX`, `GEN`), explicitly separating GAAP EBITDA from Non-GAAP NEBITDA so peer multiples remain strictly apples-to-apples. Across all 10 peers, median LTM GAAP EV/EBITDA is **18.8x** and median Forward P/E is **14.0x**; within the five most directly comparable mature/value recurring-software peers (`INTU`, `AKAM`, `DBX`, `GEN`, `WIX`), median LTM GAAP EV/EBITDA is **11.5x** and median Forward P/E is **10.7x**. At **10.9x LTM GAAP EV/EBITDA** (**8.9x Non-GAAP NEBITDA**), GoDaddy trades at a discount even to slower-growing legacy peers like Dropbox (12.8x EV/EBITDA on 0.5% growth) and Akamai (18.8x on 6.4% growth). Applying conservative **10.5x–14.5x (Base 12.5x)** multiples to FY2027E GAAP EBITDA ($1,562.7M) and FY2027E True Post-SBC FCF ($1,407.7M) implies **$137.46/share** and **$143.12/share**, respectively."
    )

    # Comparable Companies Table extracted directly from Comparable Companies tab
    comp_hdrs = ["Company (Ticker)", "Price", "EV ($M)", "LTM Rev", "Rev Gr", "Gross Mgn", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in list(range(5, 15)) + [16, 17, 18, 19, 20, 22, 24, 25]:
        nm = ws_c.cell(r, 1).value
        px = fmt_px(ws_c.cell(r, 2).value) if isinstance(ws_c.cell(r, 2).value, (int, float)) else "—"
        ev = fmt_usd(ws_c.cell(r, 6).value) if isinstance(ws_c.cell(r, 6).value, (int, float)) else "—"
        rv = fmt_usd(ws_c.cell(r, 7).value) if isinstance(ws_c.cell(r, 7).value, (int, float)) else "—"
        rg = fmt_pct(ws_c.cell(r, 8).value) if isinstance(ws_c.cell(r, 8).value, (int, float)) else "—"
        gm = fmt_pct(ws_c.cell(r, 9).value) if isinstance(ws_c.cell(r, 9).value, (int, float)) else "—"
        em = fmt_pct(ws_c.cell(r, 11).value) if isinstance(ws_c.cell(r, 11).value, (int, float)) else "—"
        evr = fmt_mult(ws_c.cell(r, 13).value) if isinstance(ws_c.cell(r, 13).value, (int, float)) else "NM"
        eve = fmt_mult(ws_c.cell(r, 14).value) if isinstance(ws_c.cell(r, 14).value, (int, float)) else "NM"
        fpe = fmt_mult(ws_c.cell(r, 15).value) if isinstance(ws_c.cell(r, 15).value, (int, float)) else ("—" if r == 25 else "NM")
        comp_rows.append([nm, px, ev, rv, rg, gm, em, evr, eve, fpe])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        title="Table 7 - Comparable Companies Operating & Valuation Multiples (as of 2026-11-27)",
        source="Yahoo Finance (yfinance) live snapshot 2026-11-27; Internal Draft Model (Comparable Companies tab). GAAP EBITDA & Non-GAAP NEBITDA explicitly separated.",
        bold_rows={10, 12, 15, 16}, highlight_rows={12, 16}, font_size=6.8,
    )

    add_chart(doc, "chart_30_comps_growth_vs_multiple.png", "Figure 23 - Comparable Companies Trading Multiples Benchmarking (as of 2026-11-27)", "Yahoo Finance (yfinance) 2026-11-27; Internal Draft Model.", width_in=5.9)

    add_body_p(
        doc,
        "**Precedent M&A Cross-Check (0% Weight in Price Target):** As a private-market valuation floor check, Permira (with General Atlantic and Accel) acquired direct rival **Squarespace (`SQSP`)** in October 2024 for $46.50/share (**$7.2B EV**, **~7.1x LTM Revenue**). Applying a deeply discounted **3.2x–4.5x (Base 3.8x) LTM Revenue** multiple to account for GoDaddy's higher Core domain mix implies **$113.42–$168.19/share (Base $138.70)**. Consistent with institutional control-premium discipline, we assign **0% weight** to precedent M&A in our standalone 12-month target."
    )

    add_section_heading(doc, "4.3 Blended Valuation Reconciliation, Football Field & Catalysts", level=2)
    val_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return"]
    val_rows = []
    for r in range(6, 12):
        val_rows.append([
            ws_v.cell(r, 1).value,
            fmt_px(ws_v.cell(r, 2).value),
            fmt_px(ws_v.cell(r, 3).value),
            fmt_px(ws_v.cell(r, 4).value),
            fmt_pct(ws_v.cell(r, 5).value),
            fmt_px(ws_v.cell(r, 6).value),
            fmt_pct(ws_v.cell(r, 7).value),
        ])
    val_rows.append(["12-Month Target Price (Rounded to $1.00)", "—", "$155.00", "—", "100.0%", "$155.00", "+50.4% (BUY)"])
    add_styled_table(
        doc, val_hdrs, val_rows,
        title="Table 8 - Multi-Methodology Valuation Summary & Blended 12-Month Target Price",
        source="Internal Draft Model (Valuation Summary tab). 60% Intrinsic Post-SBC DCF / 40% Relative Comps / 0% Precedent M&A.",
        bold_rows={5, 6}, highlight_rows={6}, font_size=7.8,
    )

    # Scenario Probability-Weighted Table
    sc_hdrs = ["Scenario", "Prob.", "FY25–30E Rev CAGR", "FY30E EBIT Mgn", "FY30E UFCF ($M)", "Blended Target", "Weighted Contrib."]
    sc_rows = [
        ["Bear Case (Case = 1)", "20.0%", "2.6%", "22.9%", "$1,038.6", "$103.42", "$20.68"],
        ["Base Case (Case = 2)", "60.0%", "5.1%", "28.4%", "$1,579.0", "$154.68", "$92.81"],
        ["Bull Case (Case = 3)", "20.0%", "7.0%", "34.7%", "$2,168.0", "$213.68", "$42.74"],
        ["Probability-Weighted Expected Value", "100.0%", "—", "—", "—", "$156.23 (+51.6%)", "$156.23"],
    ]
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        title="Table 9 - Scenario Probability-Weighted Expected Value Cross-Check",
        source="Internal Draft Model (Valuation Summary & Scenarios tabs). Exact SUMPRODUCT verified = $156.23.",
        bold_rows={1, 3}, highlight_rows={3}, font_size=7.8,
    )

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 24 - GoDaddy Inc. (GDDY) Multi-Methodology Valuation Football Field", "Internal Draft Model (Valuation Summary tab); Market Price as of 2026-11-27 (yfinance).", width_in=5.95)

    add_body_p(
        doc,
        "**Key 12-Month Catalysts:** (1) **December 1, 2026 Investor Night (Tempe, AZ)** refreshing multi-year NEBITDA/FCF targets and live Airo AI Builder / Developer Platform demos; (2) **Q4 / FY2026 Earnings & FY2027 Guidance (Feb 2027)** confirming high-end FY2026 delivery (~$5.25B rev, >33% NEBITDA, ~$1.8B FCF) and replenishing GoDaddy's buyback authorization ($854.2M remaining at Q3 2026); (3) **Airo Scaling Toward $200M+ Run Rate** in 2027, visibly re-accelerating A&C bookings; and (4) **ICANN 2026 New gTLD Expansion Program** contract wins offsetting `.co`/`.us` registry runoff."
    )

    # =========================================================================
    # APPENDICES A, B & C (MANDATORY!)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "APPENDIX A: EXTENDED 10-YEAR HISTORICAL & PROJECTED MODEL SUMMARY", level=1)
    ext_cols = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12]  # FY21A..FY30E (all 10 annual years!)
    ext_hdrs = ["Metric ($M, exc. per share)"] + [ws_is.cell(4, c).value.replace("FY20", "'") for c in ext_cols]
    ext_rows = [
        ["Total Revenue"] + [fmt_usd(ws_is.cell(5, c).value) for c in ext_cols],
        ["A&C Revenue"] + [fmt_usd(ws_rev.cell(6, c).value) for c in ext_cols],
        ["Core Platform Revenue"] + [fmt_usd(ws_rev.cell(10, c).value) for c in ext_cols],
        ["Gross Profit (excl. D&A)"] + [fmt_usd(ws_is.cell(8, c).value) for c in ext_cols],
        ["GAAP EBIT"] + [fmt_usd(ws_is.cell(18, c).value) for c in ext_cols],
        ["GAAP EBITDA (Post-SBC)"] + [fmt_usd(ws_is.cell(32, c).value) for c in ext_cols],
        ["NEBITDA (Non-GAAP)"] + [fmt_usd(ws_is.cell(30, c).value) for c in ext_cols],
        ["Stock-Based Comp (SBC)"] + [fmt_usd(ws_is.cell(34, c).value) for c in ext_cols],
        ["GAAP Net Income"] + [fmt_usd(ws_is.cell(28, c).value) for c in ext_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_px(ws_is.cell(40, c).value) for c in ext_cols],
        ["Operating Cash Flow"] + [fmt_usd(ws_cf.cell(16, c).value) for c in ext_cols],
        ["True Post-SBC FCF"] + [fmt_usd(ws_cf.cell(39, c).value) for c in ext_cols],
        ["Total Deferred Revenue"] + [fmt_usd(ws_rev.cell(46, c).value) for c in ext_cols],
        ["ARPU ($)"] + [f"${ws_rev.cell(43,c).value:.0f}" for c in ext_cols],
    ]
    add_styled_table(
        doc, ext_hdrs, ext_rows,
        title="Table A1 - Full 10-Year Historical & Projected Financial Summary (FY2021A–FY2030E)",
        source="GoDaddy SEC Form 10-K/10-Q Filings (FY2021A–FY2025A); Internal Draft Model (FY2026E–FY2030E) [ASSUMPTION].",
        bold_rows={0, 4, 6, 9, 11}, highlight_rows={0, 11}, font_size=6.8,
    )

    add_section_heading(doc, "APPENDIX B: DATA SOURCES & PRIMARY REFERENCES", level=1)
    sources_list = [
        ("GoDaddy Inc. FY2025 Form 10-K (filed 2026-02-25) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971126000010/gddy-20251231.htm"),
        ("GoDaddy Inc. Q3 2026 Form 10-Q (filed 2026-10-30) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971126000120/gddy-20260930.htm"),
        ("GoDaddy Inc. Q3 2026 Earnings Release (Form 8-K Ex. 99.1, filed 2026-10-29) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971126000117/gddyex991-20260930xq3earni.htm"),
        ("GoDaddy Inc. FY2025 Earnings Release (Form 8-K Ex. 99.1, filed 2026-02-24) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971126000008/gddyex991x20251231xq4earni.htm"),
        ("GoDaddy Inc. 2026 Definitive Proxy Statement (Form DEF 14A, filed 2026-04-24) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971126000030/gddy-20260423.htm"),
        ("GoDaddy Inc. FY2023 Form 10-K (filed 2024-02-29) — SEC EDGAR", "https://www.sec.gov/Archives/edgar/data/1609711/000160971124000022/gddy-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0001609711)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0001609711.json"),
        ("GoDaddy Investor Relations Portal", "https://investors.godaddy.net"),
        ("GoDaddy Newsroom — 2026 Press Releases (Airo AI Builder, Nov 16, 2026)", "https://aboutus.godaddy.net/newsroom/news-releases/2026/default.aspx"),
        ("Permira Completes Acquisition of Squarespace ($7.2B EV, Oct 17, 2024)", "https://www.permira.com/news-and-insights/announcements/permira-completes-acquisition-of-squarespace"),
    ]
    for label, url in sources_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(2.5)
        r = p.add_run("• "); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.8); r.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body_p(doc, "Market Data & Peer Trading Multiples: Yahoo Finance (yfinance) live closing prices, 52-week ranges, 5-year monthly beta, US 10-Year Treasury yield (^TNX), S&P 500 index (^GSPC), and comparable company financials captured as of November 27, 2026. Industry context incorporates VeriSign Domain Name Industry Brief (as cited in GoDaddy FY2025 Form 10-K), Domain Name Wire / Webhosting.Today (.co and .us registry transition coverage, 2025–2026), and Starboard Value Active-Passive Investor Summit presentations (Oct 2023 & Oct 2025).", font_size=8.5)

    add_section_heading(doc, "APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS (MANDATORY)", level=1)
    disc_items = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft prepared with AI assistance and has not been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst. It is staged exclusively for internal review and must not be distributed externally or relied upon for trading decisions.",
        "**Not Investment Advice / No Solicitation:** This draft does not constitute personalized investment advice, a recommendation, an offer to sell, or a solicitation of an offer to buy any security, including shares of GoDaddy Inc. (NYSE: GDDY) or any comparable company mentioned herein.",
        "**Data Sources, Assumptions & GAAP Reconciliation Notice:** Historical financial statements are sourced from primary SEC EDGAR filings cited in Appendix B and verified deterministically against SEC XBRL records. All forward projections, scenario parameters, WACC inputs, and target multiples represent illustrative analyst assumptions ([ASSUMPTION]) subject to human analyst verification. Any unverified figure is explicitly tagged [UNSOURCED]. GAAP measures (Operating Income, GAAP EBITDA, GAAP Diluted EPS, Post-SBC Levered FCF) and Management Non-GAAP measures (NEBITDA, Management FCF) are explicitly separated and reconciled throughout.",
        "**Standardized Rating Scale:** Ratings follow a uniform 12-month expected return scale: BUY (>= +15.0% implied return), HOLD (-10.0% to +15.0%), SELL (<= -10.0%).",
    ]
    for di in disc_items:
        add_body_p(doc, di, space_after=4.0, font_size=8.5)

    sign_tbl = doc.add_table(rows=2, cols=3)
    sign_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sign_tbl)
    for j, h in enumerate(["Prepared for Review By", "Supervisory Analyst Review", "Draft Date / Market Anchor"]):
        c = sign_tbl.rows[0].cells[j]
        set_cell_bg(c, SUBHDR_HEX); set_cell_margins(c, top=35, bottom=35, left=60, right=60)
        p = c.paragraphs[0]; r = p.add_run(h); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = NAVY_RGB
    for j, v in enumerate(["[ANALYST NAME — REVIEW REQUIRED]", "[SUPERVISORY REVIEW — PENDING]", "2026-11-30 (Close: 2026-11-27)"]):
        c = sign_tbl.rows[1].cells[j]
        set_cell_bg(c, "FFFFFF"); set_cell_margins(c, top=40, bottom=40, left=60, right=60)
        p = c.paragraphs[0]; r = p.add_run(v); r.bold = True; r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = DARK_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_docx()
