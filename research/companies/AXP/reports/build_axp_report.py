#!/usr/bin/env python3
"""
Programmatically assemble the institutional-grade Initiating Coverage Report DOCX
for American Express Company (NYSE: AXP) using python-docx + openpyxl (data_only=True).

Output: research/companies/AXP/reports/AXP_Initiation_Report_2026-11-30.docx
"""

from __future__ import annotations

import json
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

ROOT = Path("research/companies/AXP")
MODEL_PATH = ROOT / "models/AXP_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports/AXP_Research_Document_2026-11-30.md"
VALUATION_MD = ROOT / "reports/AXP_Valuation_Analysis_2026-11-30.md"
CHARTS_DIR = ROOT / "reports/charts"
OUT_DOCX = ROOT / "reports/AXP_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
HEADER_HEX = "D9E1F2"
SUBTOTAL_HEX = "E9EDF4"
TOTAL_HEX = "BDD7EE"
ACCENT_HEX = "FFF2CC"
ZEBRA_HEX = "F7F9FC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


# ---------------------------------------------------------------------------
# Low-level XML / Styling Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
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
    sz.set(qn("w:val"), "18")
    r_pr.append(sz)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)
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


def add_formatted_runs(p, text: str, font_size: float = 9.5, default_color=DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`) into clean native Word runs with zero raw tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = default_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = default_color


def add_heading_1(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.bold = True
    r.font.color.rgb = NAVY_RGB
    # Bottom navy accent rule
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="{NAVY_HEX}"/></w:pBdr>')
    p._p.get_or_add_pPr().append(pBdr)


def add_heading_2(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.replace("`", ""))
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.bold = True
    r.font.color.rgb = NAVY_RGB


def add_body(doc: Document, text: str, space_after: float = 4.5, font_size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, font_size=font_size)


def add_bullet(doc: Document, text: str, marker: str = "• ", font_size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rm = p.add_run(marker)
    rm.font.name = "Calibri"
    rm.font.size = Pt(font_size)
    rm.bold = True
    rm.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, font_size=font_size)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    col_widths: list[float] | None = None,
    bold_rows: set[int] | None = None,
    highlight_rows: dict[int, str] | None = None,
    font_size: float = 8.2,
    source_note: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or {}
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
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=55, bottom=55, left=65, right=65)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for r_idx, rdata in enumerate(rows):
        row_obj = tbl.rows[r_idx + 1]
        r_trPr = row_obj._tr.get_or_add_trPr()
        r_trPr.append(OxmlElement("w:cantSplit"))
        is_bld = r_idx in bold_rows
        bg = highlight_rows.get(r_idx, ZEBRA_HEX if r_idx % 2 == 1 else None)
        for c_idx, val in enumerate(rdata):
            cell = row_obj.cells[c_idx]
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=42, bottom=42, left=65, right=65)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val).replace("`", "").replace("**", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bld
            r.font.color.rgb = NAVY_RGB if is_bld else DARK_RGB

    if col_widths:
        for row_obj in tbl.rows:
            for c_idx, w in enumerate(col_widths):
                row_obj.cells[c_idx].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(6)
        sr = sp.add_run(f"Source: {source_note}")
        sr.font.name = "Calibri"
        sr.font.size = Pt(7.8)
        sr.italic = True
        sr.font.color.rgb = SLATE_RGB


fig_counter = 1


def add_figure(doc: Document, fname: str, title: str, source: str, width_in: float = 5.9) -> None:
    global fig_counter
    img_path = CHARTS_DIR / fname
    if not img_path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {img_path}")
    cap = doc.add_paragraph()
    cap.paragraph_format.space_before = Pt(5)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    r = cap.add_run(f"Figure {fig_counter} — {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.5)
    r.bold = True
    r.font.color.rgb = NAVY_RGB

    pic_p = doc.add_paragraph()
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.space_before = Pt(0)
    pic_p.paragraph_format.space_after = Pt(2)
    pic_p.paragraph_format.keep_with_next = True
    pic_p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))

    src_p = doc.add_paragraph()
    src_p.paragraph_format.space_before = Pt(0)
    src_p.paragraph_format.space_after = Pt(7)
    sr = src_p.add_run(f"Source: {source}")
    sr.font.name = "Calibri"
    sr.font.size = Pt(7.8)
    sr.italic = True
    sr.font.color.rgb = SLATE_RGB
    fig_counter += 1


def parse_md_section(md_text: str, section_num: int) -> list[str]:
    """Extract lines of a numbered ## N. section from Task 1 markdown."""
    lines = md_text.splitlines()
    start = None
    for i, ln in enumerate(lines):
        if re.match(rf"^##\s+{section_num}\.\s+", ln):
            start = i + 1
            break
    if start is None:
        return []
    out = []
    for ln in lines[start:]:
        if re.match(r"^##\s+\d+\.\s+", ln):
            break
        out.append(ln)
    return out


def render_md_lines(doc: Document, lines: list[str]) -> None:
    """Render clean markdown prose, subheadings, bullets, and tables into native Word elements."""
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_heading_2(doc, ln[4:].strip())
            i += 1
            continue
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Parse markdown table
            hdrs = [c.strip() for c in ln.strip("|").split("|")]
            i += 2
            trows = []
            brows = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                rcells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("**" in c for c in rcells):
                    brows.add(len(trows))
                trows.append([c.replace("**", "").replace("*", "") for c in rcells])
                i += 1
            add_styled_table(doc, hdrs, trows, bold_rows=brows, font_size=7.6)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            m_num = re.match(r"^(\d+\.)\s+(.*)$", ln)
            if m_num:
                add_bullet(doc, m_num.group(2), marker=f"{m_num.group(1)} ")
            else:
                add_bullet(doc, ln[2:].strip(), marker="• ")
            i += 1
            continue
        # Regular paragraph (skip italicized standalone source notes handled separately)
        if ln.startswith("*Source:") and ln.endswith("*"):
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(5)
            r = p.add_run(ln.strip("*").replace("`", ""))
            r.font.name = "Calibri"
            r.font.size = Pt(7.8)
            r.italic = True
            r.font.color.rgb = SLATE_RGB
        else:
            add_body(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v, dec=1) -> str:
    if v is None:
        return "—"
    return f"{float(v)*100:.{dec}f}%"


def fmt_curr(v, dec=2) -> str:
    if v is None:
        return "—"
    v = float(v)
    return f"(${abs(v):,.{dec}f})" if v < 0 else f"${v:,.{dec}f}"


def fmt_mult(v, dec=1) -> str:
    if v is None:
        return "—"
    return f"{float(v):.{dec}f}x"


# ---------------------------------------------------------------------------
# Main DOCX Assembly
# ---------------------------------------------------------------------------
def build_report() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    research_txt = RESEARCH_MD.read_text(encoding="utf-8")

    doc = Document()
    # Page setup: US Letter, 0.75" margins (7.0" usable width; charts capped at <= 6.0")
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.65)
        sec.bottom_margin = Inches(0.65)
        sec.left_margin = Inches(0.75)
        sec.right_margin = Inches(0.75)
        sec.different_first_page_header_footer = True

        # Running Header (Pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("AMERICAN EXPRESS COMPANY (NYSE: AXP)  |  INITIATING COVERAGE  |  DRAFT — INTERNAL ANALYST REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = SLATE_RGB

        # Running Footer (Pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   Page ")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(8)
        fr1.font.color.rgb = SLATE_RGB
        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8)
        add_field(r_pg, "PAGE")
        fr2 = fp.add_run(" of ")
        fr2.font.name = "Calibri"
        fr2.font.size = Pt(8)
        fr2.font.color.rgb = SLATE_RGB
        r_np = fp.add_run()
        r_np.font.name = "Calibri"
        r_np.font.size = Pt(8)
        add_field(r_np, "NUMPAGES")

        # Page 1 Footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr_f1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Report Date: 2026-11-30  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        fr_f1.font.name = "Calibri"
        fr_f1.font.size = Pt(7.8)
        fr_f1.font.color.rgb = RED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEARSHEET
    # =========================================================================
    # Draft Warning Strip
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(3)
    r_d = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_d.font.name = "Calibri"
    r_d.font.size = Pt(8.5)
    r_d.bold = True
    r_d.font.color.rgb = RED_RGB

    # Navy Masthead Banner Table
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = mast.rows[0].cells[0], mast.rows[0].cells[1]
    set_cell_shading(c_l, NAVY_HEX)
    set_cell_shading(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=55, bottom=55, left=90, right=50)
    set_cell_margins(c_r, top=55, bottom=55, left=50, right=90)
    c_l.width = Inches(4.85)
    c_r.width = Inches(2.15)
    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(0)
    rl1 = pl.add_run("INITIATING COVERAGE\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("American Express Company (NYSE: AXP)")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(13.5); rl2.bold = True; rl2.font.color.rgb = WHITE_RGB
    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(12); rr1.bold = True; rr1.font.color.rgb = RGBColor(0xFF, 0xF2, 0xCC)
    rr2 = pr.add_run("12M Target: $334.00 (+5.6%) | 2026-11-30")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(8.0); rr2.font.color.rgb = WHITE_RGB

    # Top 2-Column Block: Left = Rating Box + Analyst Review Block; Right = Figure 1 Stock Chart
    top_tbl = doc.add_table(rows=1, cols=2)
    top_tbl.autofit = False
    top_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tl, tr = top_tbl.rows[0].cells[0], top_tbl.rows[0].cells[1]
    tl.width = Inches(2.85)
    tr.width = Inches(4.15)
    set_cell_shading(tl, ZEBRA_HEX)
    set_cell_margins(tl, top=45, bottom=45, left=75, right=60)
    set_cell_margins(tr, top=25, bottom=25, left=50, right=20)

    kv_items = [
        ("Rating:", "HOLD (Standardized Scale)"),
        ("Price (2026-11-27):", "$316.40"),
        ("12M Price Target:", "$334.00 (+5.6%)"),
        ("Expected Total Return:", "+6.9% (incl. 1.3% FY27E Div.)"),
        ("52-Week Range:", "$290.97 – $387.49"),
        ("Diluted Shares (TSM):", "676.46M"),
        ("Diluted Market Cap:", "$214.0B"),
        ("Q3 2026 CET1 / TBVPS:", "10.9% / $43.01"),
        ("FY27E ROCE / ROTCE:", "36.4% / 42.9%"),
        ("Discount Rate (Ke) / g:", "9.89% / 3.25%"),
        ("Scenario Range:", "$200 Bear / $334 Base / $427 Bull"),
        ("Sector / Charter:", "Financials / U.S. Bank Holding Co."),
        ("Analyst Review:", "[ANALYST NAME — REVIEW REQUIRED]"),
    ]
    for idx_k, (k, v) in enumerate(kv_items):
        p = tl.paragraphs[0] if idx_k == 0 else tl.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2)
        rk = p.add_run(f"{k} ")
        rk.font.name = "Calibri"; rk.font.size = Pt(7.8); rk.bold = True; rk.font.color.rgb = NAVY_RGB
        rv = p.add_run(v)
        rv.font.name = "Calibri"; rv.font.size = Pt(7.8); rv.bold = (idx_k in (0, 1, 2)); rv.font.color.rgb = DARK_RGB

    # Right cell: Figure 1 Stock Chart (sized 3.55" inside 4.15" cell with zero clipping)
    global fig_counter
    p_f1 = tr.paragraphs[0]
    p_f1.paragraph_format.space_after = Pt(1.5)
    rf1 = p_f1.add_run(f"Figure {fig_counter} — AXP 24-Month Stock Price Performance vs. S&P 500")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(8.2); rf1.bold = True; rf1.font.color.rgb = NAVY_RGB
    p_img = tr.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_after = Pt(1)
    p_img.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(3.55))
    p_f1s = tr.add_paragraph()
    p_f1s.paragraph_format.space_after = Pt(0)
    rf1s = p_f1s.add_run("Source: Yahoo Finance (yfinance) daily closes through 2026-11-27; internal draft model.")
    rf1s.font.name = "Calibri"; rf1s.font.size = Pt(6.8); rf1s.italic = True; rf1s.font.color.rgb = SLATE_RGB
    fig_counter += 1

    # Section Bar
    bar = doc.add_table(rows=1, cols=1)
    bar.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = bar.rows[0].cells[0]
    bc.width = Inches(7.0)
    set_cell_shading(bc, HEADER_HEX)
    set_cell_margins(bc, top=30, bottom=30, left=75, right=75)
    bp = bc.paragraphs[0]
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("INITIATING COVERAGE — HOLD | ELITE CLOSED-LOOP COMPOUNDER FAIRLY PRICED AT 4.94% 10Y YIELD")
    br.font.name = "Calibri"; br.font.size = Pt(9.0); br.bold = True; br.font.color.rgb = NAVY_RGB

    # 4 Quantified Square Bullets
    p1_bullets = [
        "**Initiating Coverage at HOLD with a $334.00 12-Month Target Price (+5.6% Price / +6.9% Total Return).** American Express (`NYSE: AXP`) combines a closed-loop merchant network (`76%` non-interest revenue, `2.23%` discount rate, `>190M` global acceptance locations) with a super-prime regulated bank (`$155.0B` digital deposits, `10.9%` CET1). Despite an `-18.3%` pullback from its `$387.49` 52-week high, elevated U.S. 10-Year Treasury yields (`4.94%`, driving CAPM Discount Rate `Ke = 9.89%`) leave intrinsic equity valuation fairly balanced at `16.1x` FY2027E GAAP EPS (`$19.68`).",
        "**Membership Fee Subscription Engine & International Scale Drive ~10% FY26E Revenue Growth.** 9M 2026 Total Revenues Net of Interest Expense rose `+10.1%` YoY to `$58,606M` (`$1,337.7B` billed business, `+9.2%`), propelled by `+16.6%` YoY Net Card Fee growth (`$8,583M`; Q3'26 avg fee/card `$136`, `+14%` YoY) following the U.S. Platinum refresh and `+14.0%` International Card Services (`ICS`) revenue expansion. Management raised FY2026 GAAP EPS guidance to `$18.30–$18.60` (`$17.60–$17.90` adj.), matching our `$18.48` GAAP / `$17.74` Adj. estimate `[ASSUMPTION]`.",
        "**Super-Prime Credit Outperformance Funds ~85% Capital Payout & 43%+ ROTCE.** October 2026 U.S. Consumer 30+ DPD (`1.2%`) and principal net write-offs (`1.6%`, Form 8-K 2026-11-16) remain roughly half to one-third of mass-market card peers. Because AXP requires only `10.5% × ΔRWA` (~15% of earnings) to fund organic loan growth, we project `$67.3B` in cumulative FY27E–FY31E Excess-Capital Distributable Equity Cash Flows (`$8.9B–$13.4B`/yr buybacks + rising dividends) while sustaining `36%–42%` ROCE and `43%–48%` ROTCE `[ASSUMPTION]`.",
        "**Key Watchpoints Keep Us Disciplined at HOLD: VCE Inflation, Commercial Lag & Capital One/Discover.** Variable Customer Engagement (`VCE`) costs climbed to `44.5%` of revenue in 9M 2026 (vs. `42.8%` FY25), Commercial Services billed business slowed to `+3%` YoY in Q3'26, and Capital One's Discover integration creates a second scaled U.S. closed-loop rival. Our `$334` target blends `40%` Excess-Capital Equity DDM (`$326.90`, `Ke 9.89%`, `g 3.25%`), `40%` Hybrid Forward P/E (`$364.14` at `18.5x`), and `20%` Gordon P/TBV vs. ROTCE (`$289.31` at `5.97x`), with Bear/Bull scenarios at `$200 / $427`.",
    ]
    for b in p1_bullets:
        add_bullet(doc, b, marker="■ ", font_size=7.9, space_after=1.8)

    # Bottom Page 1 Financial & Valuation Summary Table (FY23A–FY28E, compact single-line rows so all 10 fit Page 1)
    p1_cols = [3, 4, 5, 7, 8, 9]  # FY23A, FY24A, FY25A, FY26E, FY27E, FY28E
    p1_hdrs = ["Key Metric ($M, except per-share)"] + [ws_is.cell(4, c).value for c in p1_cols]
    p1_rows = [
        ["Total Revenues Net of Interest Expense"] + [fmt_m(ws_is.cell(17, c).value) for c in p1_cols],
        ["  Revenue YoY Growth (%)"] + [fmt_pct(ws_is.cell(16, c).value) for c in p1_cols],
        ["Net Card Fees (Recurring Membership)"] + [fmt_m(ws_is.cell(7, c).value) for c in p1_cols],
        ["Provisions for Credit Losses"] + [fmt_m(ws_is.cell(21, c).value) for c in p1_cols],
        ["GAAP Net Income (SBC Expensed)"] + [fmt_m(ws_is.cell(34, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($/sh)"] + [fmt_curr(ws_is.cell(40, c).value) for c in p1_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $/sh)"] + [fmt_curr(ws_is.cell(43, c).value) for c in p1_cols],
        ["ROCE / ROTCE (%)"] + [f"{ws_bs.cell(47, c).value*100:.1f}% / {ws_bs.cell(48, c).value*100:.1f}%" for c in p1_cols],
        ["CET1 Capital Ratio (%)"] + [fmt_pct(ws_bs.cell(43, c).value) for c in p1_cols],
        ["P/E (at $316.40) / P/TBV (x)"] + [f"{316.40/ws_is.cell(40, c).value:.1f}x / {316.40/ws_bs.cell(46, c).value:.1f}x" for c in p1_cols],
    ]
    tbl_p1 = doc.add_table(rows=1 + len(p1_rows), cols=len(p1_hdrs))
    tbl_p1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_p1)
    p1_widths = [2.45, 0.76, 0.76, 0.76, 0.76, 0.76, 0.75]
    for c_idx, h in enumerate(p1_hdrs):
        cell = tbl_p1.rows[0].cells[c_idx]
        cell.width = Inches(p1_widths[c_idx])
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=28, bottom=28, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(7.2); r.bold = True; r.font.color.rgb = WHITE_RGB
    for r_idx, rdata in enumerate(p1_rows):
        is_b = r_idx in {0, 4, 5}
        bg = {0: SUBTOTAL_HEX, 5: TOTAL_HEX}.get(r_idx, ZEBRA_HEX if r_idx % 2 == 1 else None)
        for c_idx, val in enumerate(rdata):
            cell = tbl_p1.rows[r_idx + 1].cells[c_idx]
            cell.width = Inches(p1_widths[c_idx])
            if bg:
                set_cell_shading(cell, bg)
            set_cell_margins(cell, top=22, bottom=22, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"; r.font.size = Pt(7.1); r.bold = is_b
            r.font.color.rgb = NAVY_RGB if is_b else DARK_RGB
    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(2)
    sp1.paragraph_format.space_after = Pt(0)
    sr1 = sp1.add_run("Source: AXP FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION]. 'A' = GAAP Actual; 'E' = Estimate. FY26E GAAP EPS includes +$0.74 net GBTG gain/restructuring.")
    sr1.font.name = "Calibri"; sr1.font.size = Pt(6.8); sr1.italic = True; sr1.font.color.rgb = SLATE_RGB

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "Table of Contents")
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_before = Pt(4)
    r_toc = p_toc.add_run()
    r_toc.font.name = "Calibri"
    r_toc.font.size = Pt(9.5)
    add_field(r_toc, 'TOC \\o "1-2" \\h \\z \\u')
    add_body(doc, "Note: Page numbers reflect automatic Word/LibreOffice field updates upon rendering.", font_size=8.0)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & RISKS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "1. Investment Thesis & Key Risks")
    add_heading_2(doc, "1.1 Core Investment Thesis — Quality Franchise, Disciplined Valuation")
    add_body(
        doc,
        "We initiate coverage of American Express Company (NYSE: AXP) with a **HOLD** rating and a **12-Month Target Price of $334.00**, representing **+5.6% implied price appreciation** (**+6.9% total return** including a 1.3% FY2027E dividend yield) from the November 27, 2026 NYSE closing price of **$316.40**. American Express operates an irreplaceable closed-loop global payments ecosystem that blends the high-margin fee durability of payment networks (76% non-interest revenues) with the super-prime credit underwriting and sticky digital deposit funding ($155.0B) of a best-in-class regulated U.S. Bank Holding Company. Yet with U.S. 10-Year Treasury yields elevated at **4.94%** (driving our CAPM Cost of Equity `Ke` to **9.89%**), current shares (`16.1x` FY2027E GAAP EPS of `$19.68` and `7.4x` Q3 2026 Tangible Book Value) fairly discount AXP's elite `36%–42%` ROCE (`43%–48%` ROTCE) compounding.",
    )

    thesis_pillars = [
        "**Pillar 1 — Recurring Membership Fee Subscription Engine:** Net Card Fees compounded at `18.1%` annually from FY2022 (`$6,070M`) to FY2025 (`$9,993M`) and accelerated `+16.6%` YoY to `$8,583M` in 9M 2026, with annualized average fee per proprietary card reaching `$136` (`+14%` YoY) in Q3 2026 after the U.S. Platinum Card refresh. We model Net Card Fees expanding from `$11,612M` in FY2026E to `$20,031M` by FY2031E (`11.5%` CAGR, lifting fee share of revenue from `13.8%` in FY25 to `17.4%` by FY31E) `[ASSUMPTION]`.",
        "**Pillar 2 — Closed-Loop Pricing Power & International White Space:** Expanding worldwide merchant acceptance past `190 million` locations (international coverage `>2x` in four years) powered `+14.0%` YoY revenue growth and `+31.3%` YoY pretax income growth in International Card Services (`ICS`) during 9M 2026 while preserving a `2.23%` consolidated average discount rate.",
        "**Pillar 3 — Super-Prime Credit Alpha & Deposit-Funded NII:** October 2026 U.S. Consumer 30+ day delinquencies (`1.2%`) and principal net write-offs (`1.6%`, Form 8-K 2026-11-16) sit at roughly half to one-third of mass-market card issuers. Combined with `$155.0B` in direct digital customer deposits (`70.1%` of gross Card balances), AXP lifted its Net Interest Yield to `8.5%` in Q3 2026.",
        "**Pillar 4 — Excess-Capital Return Machine (`$67.3B` Cumulative FY27E–FY31E Distributable Cash Flows):** At `10.9%` CET1 (well above its `7.0%` regulatory minimum), AXP only needs to retain `10.5% × ΔRWA` (~15% of net income) to self-fund `7%` annual loan growth, freeing `~85%` of GAAP Net Income for rising common dividends (`$3.80` FY26E → `$7.48` FY31E) and `$8.9B–$13.4B`/year in share repurchases (retiring ~20% of diluted shares over five years) `[ASSUMPTION]`.",
        "**Pillar 5 — Valuation Discipline & Clear Upgrade/Downgrade Triggers:** Our Equity DDM (`$326.90`), Residual Income cross-check (`$323.54`), Gordon P/TBV (`$289.31`), and Hybrid Forward P/E (`$364.14`) converge at `$334.00` (`HOLD`). A pullback toward `$285–$290` (`>= +15%` upside) or a `-50 bps` drop in 10Y Treasury yields (`+$27.77/sh` DDM lift) paired with Commercial Services re-acceleration would trigger an upgrade to `BUY`.",
    ]
    for p_txt in thesis_pillars:
        add_bullet(doc, p_txt, marker="■ ")

    add_heading_2(doc, "1.2 Balanced Assessment — Disconfirming Evidence & Monitoring KPIs")
    add_body(
        doc,
        "Consistent with institutional research objectivity, we highlight four concrete headwinds tempering near-term multiple expansion: (1) **VCE cost creep** (`44.5%` of revenue in 9M 2026 vs. `42.8%` in FY2025, driven by `+44%` YoY growth in Card Member Services); (2) **Commercial Services spend deceleration** (`+3%` YoY Q3'26 billed business and `-11%` cards-in-force following small-business HFS divestitures); (3) **Capital One / Discover closed-loop competition**, establishing a second scaled U.S. three-party network; and (4) **Delta co-brand concentration** (`~13%` of worldwide billed business and `~21%` of worldwide loans) alongside a `$2.8B` capital commitment for AXP's new 2 World Trade Center headquarters.",
    )

    kpi_hdrs = ["Monitoring KPI", "Q3 / Oct 2026 Actual", "FY2027E Base [ASSUMPTION]", "Upgrade Trigger (BUY)", "Kill-Switch (SELL)"]
    kpi_rows = [
        ["Billed Business YoY Growth", "+8% Q3 / +9% 9M26", "+7.9%", "Sustains >= +9% (CS >= +6%)", "< +4.5% for 2+ quarters"],
        ["Net Card Fees YoY Growth", "+16% Q3 / +17% 9M26", "+13.5%", "Sustains >= +14%", "Falls < +8% (fee fatigue)"],
        ["VCE % of Total Revenue", "44.5% (9M26)", "44.5%", "Declines < 43.8%", "Breaches > 45.8%"],
        ["U.S. Consumer Principal NCO", "1.6% (Oct'26 8-K)", "2.15% (Total Card)", "Holds <= 1.9%", "Exceeds > 2.75%"],
        ["CET1 Capital Ratio", "10.9% (Q3'26)", "10.50%", "10.5%+ with $9B+ buybacks", "Drops < 9.75%"],
    ]
    add_styled_table(
        doc, kpi_hdrs, kpi_rows,
        col_widths=[1.55, 1.25, 1.35, 1.45, 1.40],
        font_size=7.8,
        source_note="AXP Q3 2026 10-Q, Nov 16 2026 Form 8-K, internal draft thesis tracker (thesis.md).",
    )

    # =========================================================================
    # SECTION 2: COMPANY 101 (Verbatim Task 1 Prose + Interspersed Charts)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "2. Company Overview, History, Management & Industry (Company 101)")

    company_sections = [
        (1, "2.1 Company Overview & Business Model", None),
        (2, "2.2 Company History & Strategic Evolution", None),
        (3, "2.3 Management Team & Corporate Governance", None),
        (4, "2.4 Products & Services Ecosystem", ("chart_07_net_card_fees_subscription_engine.png", "Net Card Fees ($B) & Average Annual Fee Per Proprietary Card ($)", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")),
        (5, "2.5 Customers & Go-to-Market Engine", ("chart_06_billed_business_and_discount_rate.png", "Proprietary Billed Business ($B) & Average Discount Rate (%)", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")),
        (6, "2.6 Industry Overview & Regulatory Landscape", None),
        (7, "2.7 Competitive Landscape & Economic Moat", ("chart_17_peer_forward_pe_comparison.png", "Hybrid Peer Benchmarking: Forward P/E Multiples (As of 2026-11-27)", "Yahoo Finance (yfinance) as of 2026-11-27; AXP FY2027E GAAP EPS ($19.68).")),
        (8, "2.8 Market Opportunity (TAM / SAM / SOM)", None),
        (9, "2.9 Comprehensive Risk Assessment (12 Risks Across 4 Categories)", None),
    ]
    for sec_num, sec_title, opt_chart in company_sections:
        add_heading_2(doc, sec_title)
        render_md_lines(doc, parse_md_section(research_txt, sec_num))
        if opt_chart:
            add_figure(doc, opt_chart[0], opt_chart[1], opt_chart[2], width_in=5.85)

    # =========================================================================
    # SECTION 3: FINANCIAL ANALYSIS, PROJECTION ASSUMPTIONS & SCENARIOS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "3. Financial Analysis, Projection Assumptions & Scenarios")

    add_heading_2(doc, "3.1 Historical Financial Performance & Closed-Loop Revenue Architecture")
    add_body(
        doc,
        "From FY2022 through FY2025, American Express expanded Total Revenues Net of Interest Expense at an **11.0% CAGR** (`$52,862M` to `$72,229M`) while compounding GAAP Diluted EPS at a **16.0% CAGR** (`$9.85` to `$15.38`), driven by post-pandemic travel recovery, sustained `18.1%` annual Net Card Fee growth, expanding net interest yields (`7.3%` FY23 to `8.1%` FY25), and consistent share count reduction (`752M` to `696M` diluted shares). Through 9M 2026, momentum remained robust: revenues grew `+10.1%` YoY to `$58,606M`, GAAP Net Income rose `+17.0%` YoY to `$9,794M` (`$14.22` GAAP EPS, `+20.0%`; `$13.49` Adjusted EPS, `+13.8%`), and Q3 2026 marked a record quarterly top line of `$20,062M`.",
    )
    add_figure(doc, "chart_02_total_revenue_trajectory.png", "Total Revenues Net of Interest Expense ($B) & YoY Growth (FY2022A–FY2031E)", "AXP FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_03_revenue_by_product_stacked_area.png", "Disaggregated Revenue Architecture — Stacked Area (FY2022A–FY2031E)", "AXP FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q, internal draft model [ASSUMPTION].")

    # Segment & Geography Revenue Tables + Charts 04 & 05
    add_heading_2(doc, "3.2 Operating Segment & Geographic Revenue Projections [ASSUMPTION]")
    add_body(
        doc,
        "Our bottom-up revenue model projects Total Revenues Net of Interest Expense rising `+10.1%` in FY2026E to **$79,541M** (aligned with management's `~10%` guidance) before moderating smoothly along an **7.7% 5-year CAGR** (`FY26E–FY31E`) to **$115,134M** by FY2031E. By segment, **U.S. Consumer Services (`USCS`)** grows from `48.2%` of consolidated revenue in FY2025 to `50.7%` by FY2031E on Millennial/Gen-Z spend and fee-card expansion, while **International Card Services (`ICS`)** gains share from `18.0%` to `19.9%` on doubled international acceptance. Geographically, non-U.S. regions (`EMEA`, `APAC`, `LACC`) expand steadily from `22.8%` of regional revenue in FY2025 to `24.7%` by FY2031E `[ASSUMPTION]`.",
    )
    add_figure(doc, "chart_05_segment_revenue_mix.png", "Revenue Mix by Reportable Operating Segment (FY2022A–FY2031E)", "AXP FY2024/FY2025 10-K Note 23, Q3 2026 Statistical Tables, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Revenue by Geographic Region — Stacked Bar (FY2022A–FY2031E)", "AXP FY2024/FY2025 10-K Geographic Footnote, internal draft model [ASSUMPTION].")

    # Table: Consolidated Income Statement (FY22A–FY31E split clean or 8 key cols: FY22A, FY23A, FY24A, FY25A, 9M26A, FY26E, FY27E, FY31E)
    is_cols = [2, 3, 4, 5, 6, 7, 8, 12]
    is_hdrs = ["Income Statement ($M, except per-share)"] + [ws_is.cell(4, c).value for c in is_cols]
    is_rows = [
        ["Discount Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in is_cols],
        ["Net Card Fees"] + [fmt_m(ws_is.cell(7, c).value) for c in is_cols],
        ["Service Fees, Processed & Other"] + [fmt_m(ws_is.cell(8, c).value) for c in is_cols],
        ["Total Non-Interest Revenues"] + [fmt_m(ws_is.cell(9, c).value) for c in is_cols],
        ["Net Interest Income (NII)"] + [fmt_m(ws_is.cell(12, c).value) for c in is_cols],
        ["Total Revenues Net of Interest Expense"] + [fmt_m(ws_is.cell(17, c).value) for c in is_cols],
        ["Total Provisions for Credit Losses"] + [fmt_m(ws_is.cell(21, c).value) for c in is_cols],
        ["Card Member Rewards"] + [fmt_m(ws_is.cell(24, c).value) for c in is_cols],
        ["Business Development"] + [fmt_m(ws_is.cell(25, c).value) for c in is_cols],
        ["Card Member Services"] + [fmt_m(ws_is.cell(26, c).value) for c in is_cols],
        ["Marketing"] + [fmt_m(ws_is.cell(27, c).value) for c in is_cols],
        ["Salaries & Employee Benefits (Incl. SBC)"] + [fmt_m(ws_is.cell(28, c).value) for c in is_cols],
        ["Other, Net (FY26E Incl. -$646M GBTG/Restr.)"] + [fmt_m(ws_is.cell(29, c).value) for c in is_cols],
        ["Total Expenses"] + [fmt_m(ws_is.cell(30, c).value) for c in is_cols],
        ["Pre-Tax Income (GAAP)"] + [fmt_m(ws_is.cell(31, c).value) for c in is_cols],
        ["Income Tax Provision"] + [fmt_m(ws_is.cell(33, c).value) for c in is_cols],
        ["Net Income (GAAP)"] + [fmt_m(ws_is.cell(34, c).value) for c in is_cols],
        ["Net Income Available to Common"] + [fmt_m(ws_is.cell(37, c).value) for c in is_cols],
        ["Weighted-Average Diluted Shares (M)"] + [f"{ws_is.cell(39, c).value:.1f}" for c in is_cols],
        ["Diluted EPS (GAAP, $/sh)"] + [fmt_curr(ws_is.cell(40, c).value) for c in is_cols],
        ["Adjusted Diluted EPS (Non-GAAP, $/sh)"] + [fmt_curr(ws_is.cell(43, c).value) for c in is_cols],
        ["VCE % of Revenue / OpEx % of Revenue"] + [f"{ws_is.cell(45, c).value*100:.1f}% / {ws_is.cell(46, c).value*100:.1f}%" for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
        bold_rows={3, 5, 13, 14, 16, 19, 20},
        highlight_rows={5: SUBTOTAL_HEX, 16: TOTAL_HEX, 19: ACCENT_HEX},
        font_size=7.0,
        source_note="AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model (AXP_Financial_Model_2026-11-30.xlsx, Income Statement tab). SBC is strictly expensed inside Salaries & Employee Benefits.",
    )

    add_heading_2(doc, "3.3 Net Interest Yield, Expense Leverage & Super-Prime Credit Projections [ASSUMPTION]")
    add_body(
        doc,
        "Three operating levers govern AXP's FY2026E–FY2031E earnings compounding: (1) **Net Interest Yield Stability (~8.2%–8.4%):** Driven by revolving Card loan growth (`7.2%` initial CAGR tapering to `6.4%`) funded ~72% by sticky digital customer deposits (`$155.0B` Q3'26 → `$237.4B` FY31E); (2) **VCE vs. Operating Expense Leverage:** We conservatively hold VCE elevated at `44.5%` in FY26E–FY27E (reflecting Platinum refresh & Centurion Lounge investments) with modest gradual improvement to `44.3%` by FY31E, while AI automation and Q3'26 restructuring drive Operating Expenses (`Salaries + Other`) down from `22.2%` in FY25 to `20.0%` by FY31E; and (3) **Credit Normalization:** Total Card balances NCOs average `2.15%` with a `2.60%` CECL ACL reserve ratio—generating `$4.85B` provisions in FY26E (benefiting from 9M26 reserve release) and `$5.87B–$7.53B` across FY27E–FY31E.",
    )
    add_figure(doc, "chart_08_net_interest_income_and_yield.png", "Net Interest Income ($B) & Net Interest Yield Expansion (FY2022A–FY2031E)", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_09_vce_and_opex_ratios.png", "Expense Architecture: VCE Intensity vs. Operating Expense Leverage", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_10_credit_quality_provisions_nco.png", "Super-Prime Credit Quality: Provisions ($B), ACL Reserve Ratio & NCO Rate", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, Nov 16 2026 8-K, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_11_gaap_net_income_and_eps.png", "Earnings Compounding: GAAP Net Income ($B) & Diluted EPS ($/sh)", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    add_heading_2(doc, "3.4 Balance Sheet, Basel III Capitalization & Excess-Capital Returns")
    add_body(
        doc,
        "American Express's balance sheet (`$310,275M` total assets at Q3 2026) is purpose-built for capital-light, high-velocity payments lending. Gross Card balances (`$221,074M`, net `$215,440M` after `$5,634M` ACL) are funded predominantly by `$155,019M` in retail/SME deposits (`70.1%` funding ratio) and `$59,953M` in diversified short- and long-term debt (`$12.2B` ABS securitizations + senior notes, augmented by `$3.0B` senior notes issued October 30, 2026). With `10.9%` CET1 at Q3 2026 vs. management's `10.0%–11.0%` target band and `7.0%` regulatory minimum, our model governs share repurchases dynamically to maintain `10.50%` CET1 every year from FY27E through FY31E—returning `$8.95B–$13.39B` annually in buybacks alongside `$2.75B–$4.05B` in common dividends while keeping Balance Sheet Checks at exactly **$0.00** across all periods and scenarios.",
    )
    bs_cols = [2, 3, 4, 5, 6, 7, 8, 12]
    bs_hdrs = ["Balance Sheet & Capital ($M, except per-share)"] + [ws_bs.cell(4, c).value for c in bs_cols]
    bs_rows = [
        ["Cash and Cash Equivalents"] + [fmt_m(ws_bs.cell(6, c).value) for c in bs_cols],
        ["Card Balances, Net of Reserves"] + [fmt_m(ws_bs.cell(7, c).value) for c in bs_cols],
        ["  Gross Card Balances"] + [fmt_m(ws_bs.cell(8, c).value) for c in bs_cols],
        ["  Allowance for Credit Losses (ACL)"] + [fmt_m(ws_bs.cell(9, c).value) for c in bs_cols],
        ["Other Loans, Net & Investments"] + [fmt_m((ws_bs.cell(11, c).value or 0) + (ws_bs.cell(12, c).value or 0)) for c in bs_cols],
        ["Premises & Equipment, Net"] + [fmt_m(ws_bs.cell(13, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_m(ws_bs.cell(16, c).value) for c in bs_cols],
        ["Customer Deposits"] + [fmt_m(ws_bs.cell(21, c).value) for c in bs_cols],
        ["Short-Term Borrowings & Long-Term Debt"] + [fmt_m((ws_bs.cell(23, c).value or 0) + (ws_bs.cell(24, c).value or 0)) for c in bs_cols],
        ["Total Liabilities"] + [fmt_m(ws_bs.cell(26, c).value) for c in bs_cols],
        ["Total Shareholders' Equity"] + [fmt_m(ws_bs.cell(34, c).value) for c in bs_cols],
        ["Tangible Common Equity (TCE)"] + [fmt_m(ws_bs.cell(41, c).value) for c in bs_cols],
        ["Risk-Weighted Assets (RWA)"] + [fmt_m(ws_bs.cell(42, c).value) for c in bs_cols],
        ["CET1 Capital Ratio (%)"] + [fmt_pct(ws_bs.cell(43, c).value, 2) for c in bs_cols],
        ["Tangible Book Value / Share ($/sh)"] + [fmt_curr(ws_bs.cell(46, c).value) for c in bs_cols],
        ["ROCE / ROTCE (%)"] + [f"{ws_bs.cell(47, c).value*100:.1f}% / {ws_bs.cell(48, c).value*100:.1f}%" for c in bs_cols],
        ["Balance Sheet Check ($M)"] + [fmt_curr(ws_bs.cell(36, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
        bold_rows={6, 9, 10, 11, 13, 14, 16},
        highlight_rows={6: SUBTOTAL_HEX, 10: TOTAL_HEX, 16: ACCENT_HEX},
        font_size=7.0,
        source_note="AXP FY2023–FY2025 10-K, Q3 2026 10-Q, internal draft model (Balance Sheet tab). Balance Check = $0.00 in all periods.",
    )

    add_figure(doc, "chart_12_card_balances_and_deposit_funding.png", "Balance Sheet Growth & Sticky Digital Deposit Funding (FY2022A–FY2031E)", "AXP FY2023–FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_13_cet1_capital_and_rwa.png", "Basel III Capital Discipline: RWA ($B) & CET1 Ratio vs. Target Band", "AXP FY2025 10-K Table 25, Q3 2026 10-Q Table 21, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_14_roce_rotce_and_tbvps.png", "Capital Efficiency: ROCE (%), ROTCE (%) & TBVPS Compounding", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    add_figure(doc, "chart_15_excess_capital_return_bridge.png", "Excess-Capital Return Engine: Buybacks, Dividends & Share Count Reduction", "AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model [ASSUMPTION].")

    add_heading_2(doc, "3.5 Bear / Base / Bull Scenario Analysis [ASSUMPTION]")
    add_body(
        doc,
        "Toggling our single workbook-wide `Case` switch (`Scenarios!B4`) dynamically recomputes all 1,472 live formulas across the 3-statement model, CET1 buybacks, and Equity DDM while preserving exact `$0.00` balance checks. Under our **Bear Case (20% probability)**, a U.S. recession slows billed business growth to `4.5%`, pushes total NCOs to `2.85%` (requiring `3.10%` ACL reserves and `$8.1B` FY27E provisions), and elevates VCE to `45.8%`, compressing FY27E EPS to `$14.76` and blended value to **$200.00 (`-36.8%`)**. Under our **Bull Case (20% probability)**, affluent Millennial/international expansion sustains `9.5%` billed business growth, `14.5%` Net Card Fee growth, `1.85%` NCOs, and `19.0%` OpEx efficiency, lifting FY27E EPS to `$22.29` (`$47.67` by FY31E) and blended value to **$427.00 (`+35.0%`)**.",
    )
    add_figure(doc, "chart_16_scenario_comparison_eps_rev.png", "Bear / Base / Bull Scenario EPS Trajectory & Implied Valuation [ASSUMPTION]", "Internal draft model (Scenarios & Valuation Summary tabs).")

    # =========================================================================
    # SECTION 4: VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "4. Valuation Analysis & 12-Month Target Price")

    add_heading_2(doc, "4.1 Equity-Level Bank Methodology & Cost of Equity (Ke = 9.89%)")
    add_body(
        doc,
        "Because American Express is a U.S. Bank Holding Company whose deposits (`$155.0B`) and securitized/senior debt (`$60.0B`) are operating card-funding inputs whose interest cost is already deducted inside Net Interest Income, **industrial EV/EBITDA and unlevered corporate WACC are deliberately excluded**. All intrinsic cash flows are modeled strictly at the common equity level (with Preferred Series E dividends of `$103.2M/yr` and Stock-Based Compensation strictly expensed) and discounted at our CAPM **Cost of Equity (`Ke`) of 9.89%** (`4.936%` live U.S. 10-Year Treasury Yield `^TNX` on 2026-11-27 + `1.10` empirical Beta × `4.50%` Damodaran implied U.S. ERP) using strict end-of-year (`EOY`, `t = 1..5`, Terminal Value at `t = 5.0`) discounting.",
    )

    # Excess-Capital DDM Table
    ddm_hdrs = ["Excess-Capital Equity DDM ($M)", "FY26E (Anc)", "FY27E (t=1)", "FY28E (t=2)", "FY29E (t=3)", "FY30E (t=4)", "FY31E (t=5)", "5Y Sum / CAGR"]
    ddm_rows = [
        ["GAAP Net Income to Common"] + [fmt_m(ws_dcf.cell(30, c).value) for c in range(2, 8)] + [fmt_pct(ws_dcf.cell(30, 8).value)],
        ["Less: Required CET1 (10.5% × ΔRWA)"] + [fmt_m(ws_dcf.cell(34, c).value) for c in range(2, 8)] + ["—"],
        ["Plus: Non-Cash Intangibles Amort."] + [fmt_m(ws_dcf.cell(35, c).value) for c in range(2, 8)] + ["—"],
        ["Excess-Capital Distributable CF"] + [fmt_m(ws_dcf.cell(36, c).value) for c in range(2, 8)] + [fmt_m(ws_dcf.cell(36, 8).value)],
        ["Implied Payout % of Common NI"] + [fmt_pct(ws_dcf.cell(37, c).value) for c in range(2, 8)] + [fmt_pct(ws_dcf.cell(37, 8).value)],
        ["EOY Discount Factor (Ke = 9.89%)"] + ["Anchor"] + [f"{ws_dcf.cell(39, c).value:.4f}" for c in range(3, 8)] + ["—"],
        ["PV of Distributable Equity CF"] + ["—"] + [fmt_m(ws_dcf.cell(40, c).value) for c in range(3, 8)] + [fmt_m(ws_dcf.cell(40, 8).value)],
    ]
    add_styled_table(
        doc, ddm_hdrs, ddm_rows,
        col_widths=[1.82, 0.72, 0.74, 0.74, 0.74, 0.74, 0.74, 0.76],
        bold_rows={0, 3, 6},
        highlight_rows={3: TOTAL_HEX, 6: SUBTOTAL_HEX},
        font_size=7.2,
        source_note="Internal draft model (DCF tab). Steady-state FY32E Distributable CF = $18,071M -> PV of Perpetuity TV (g=3.25%, t=5.0) = $169,976M (76.9% of Equity Value); plus Q3'26 Excess CET1 $981M = $221,134M / 676.46M TSM shares = $326.90/sh.",
    )
    add_body(
        doc,
        "**Terminal Value & Residual Income Cross-Check:** Perpetuity Terminal Value accounts for **76.9%** of implied intrinsic equity value (`$169,976M / $221,134M`), modestly above the `50%–70%` mature-industrial diagnostic benchmark due to AXP's durable `36%–42%` ROCE compounding over a 5-year explicit window (we intentionally retain fundamental `Ke = 9.89%` and `g = 3.25%` rather than artificially tuning assumptions). Cross-checking via our **Residual Income (Excess-Return on Equity) Model** (`$34,637M` Beg. FY27E Common Equity + `$44,335M` PV Explicit RI + `$139,888M` PV Terminal RI = `$218,860M`) yields **$323.54/sh**, reconciling within `1.0%` of Perpetuity DDM (`$326.90`), while **Exit P/E DDM** (`17.5x` FY31E NI discounted at `t = 5.0`) implies **$378.97/sh**.",
    )
    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", "Excess-Capital Equity DDM 2-Way Sensitivity Heatmap (Ke vs. Terminal g)", "Internal draft model (DCF!B68:F72 live SUMPRODUCT sensitivity formulas).")

    add_heading_2(doc, "4.2 Comparable Companies & P/TBV vs. ROTCE Benchmarking")
    comp_hdrs = ["Company", "Ticker", "Price", "Mkt Cap ($B)", "Trail P/E", "Fwd P/E", "P/B (x)", "ROE (%)", "Div. Yield"]
    comp_rows = []
    for r in range(6, 14):
        comp_rows.append([
            str(ws_comp.cell(r, 1).value), str(ws_comp.cell(r, 2).value),
            fmt_curr(ws_comp.cell(r, 4).value), f"${ws_comp.cell(r, 5).value:,.1f}",
            fmt_mult(ws_comp.cell(r, 6).value), fmt_mult(ws_comp.cell(r, 7).value),
            fmt_mult(ws_comp.cell(r, 8).value, 2), fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 10).value, 2),
        ])
    for r in [18, 19, 20, 21, 22, 23, 24]:
        comp_rows.append([
            str(ws_comp.cell(r, 1).value), "—", "—", f"${ws_comp.cell(r, 5).value:,.1f}",
            fmt_mult(ws_comp.cell(r, 6).value), fmt_mult(ws_comp.cell(r, 7).value),
            fmt_mult(ws_comp.cell(r, 8).value, 2), fmt_pct(ws_comp.cell(r, 9).value),
            fmt_pct(ws_comp.cell(r, 10).value, 2),
        ])
    comp_rows.append([
        "American Express (Subject Model)", "AXP", fmt_curr(ws_comp.cell(15, 4).value),
        f"${ws_comp.cell(15, 5).value:,.1f}", fmt_mult(ws_comp.cell(15, 6).value),
        fmt_mult(ws_comp.cell(15, 7).value), fmt_mult(ws_comp.cell(15, 8).value, 2),
        fmt_pct(ws_comp.cell(15, 9).value), fmt_pct(ws_comp.cell(15, 10).value, 2),
    ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[1.85, 0.50, 0.65, 0.78, 0.65, 0.65, 0.64, 0.64, 0.64],
        bold_rows={10, 13, 14, 15},
        highlight_rows={10: TOTAL_HEX, 13: SUBTOTAL_HEX, 14: SUBTOTAL_HEX, 15: ACCENT_HEX},
        font_size=7.2,
        source_note="Yahoo Finance (yfinance) as of 2026-11-27; AXP multiples linked live to internal draft model (Comparable Companies tab).",
    )
    add_figure(doc, "chart_18_peer_pb_vs_roe_scatter.png", "Bank & Card Issuer Valuation Map: Price-to-Book (P/B) vs. ROE", "Yahoo Finance (yfinance) as of 2026-11-27; V/MA excluded as asset-light P/B outliers; AXP internal model.")

    add_heading_2(doc, "4.3 Multi-Methodology Valuation Summary & Football Field")
    vs_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)"]
    vs_rows = []
    for r in range(6, 13):
        vs_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_curr(ws_val.cell(r, 2).value), fmt_curr(ws_val.cell(r, 3).value),
            fmt_curr(ws_val.cell(r, 4).value), fmt_pct(ws_val.cell(r, 5).value),
            fmt_curr(ws_val.cell(r, 7).value),
        ])
    add_styled_table(
        doc, vs_hdrs, vs_rows,
        col_widths=[3.10, 0.75, 0.78, 0.75, 0.72, 0.90],
        bold_rows={0, 1, 2, 6},
        highlight_rows={6: TOTAL_HEX},
        font_size=7.6,
        source_note="Internal draft model (Valuation Summary tab). Exact weighted target $334.28 rounds to $334.00 (+5.6% price return / +6.9% total return -> HOLD).",
    )
    add_figure(doc, "chart_32_valuation_football_field.png", "American Express (NYSE: AXP) — Valuation Football Field Summary", "Internal draft model (Valuation Summary tab); NYSE close 2026-11-27 ($316.40).")

    # =========================================================================
    # APPENDICES (A: Extended Model Schedules, B: Data Sources w/ Hyperlinks, C: Mandatory Disclosures)
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "Appendix A: Cash Flow Statement & Extended Model Schedules")
    cf_cols = [2, 3, 4, 5, 6, 7, 8, 12]
    cf_hdrs = ["Cash Flow Statement ($M)"] + [ws_cf.cell(4, c).value for c in cf_cols]
    cf_rows = [
        ["GAAP Net Income"] + [fmt_m(ws_cf.cell(6, c).value) for c in cf_cols],
        ["Provisions for Credit Losses"] + [fmt_m(ws_cf.cell(7, c).value) for c in cf_cols],
        ["Depreciation & Amortization"] + [fmt_m(ws_cf.cell(8, c).value) for c in cf_cols],
        ["Stock-Based Compensation"] + [fmt_m(ws_cf.cell(9, c).value) for c in cf_cols],
        ["Net Cash Provided by Operating Activities (CFO)"] + [fmt_m(ws_cf.cell(14, c).value) for c in cf_cols],
        ["Net Increase in Card Balances & Other Loans"] + [fmt_m(ws_cf.cell(17, c).value) for c in cf_cols],
        ["Purchase of Premises & Equipment (CapEx)"] + [fmt_m(ws_cf.cell(18, c).value) for c in cf_cols],
        ["Net Cash Used in Investing Activities (CFI)"] + [fmt_m(ws_cf.cell(20, c).value) for c in cf_cols],
        ["Net Increase in Customer Deposits"] + [fmt_m(ws_cf.cell(23, c).value) for c in cf_cols],
        ["Net Long-Term Debt Issuance / (Repayment)"] + [fmt_m(ws_cf.cell(25, c).value) for c in cf_cols],
        ["Common Share Repurchases"] + [fmt_m(ws_cf.cell(28, c).value) for c in cf_cols],
        ["Dividends Paid (Common + Preferred)"] + [fmt_m(ws_cf.cell(29, c).value) for c in cf_cols],
        ["Net Cash from Financing Activities (CFF)"] + [fmt_m(ws_cf.cell(30, c).value) for c in cf_cols],
        ["Ending Cash & Cash Equivalents"] + [fmt_m(ws_cf.cell(34, c).value) for c in cf_cols],
        ["Total Capital Returned to Common Shareholders"] + [fmt_m(ws_cf.cell(36, c).value) for c in cf_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.12, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61, 0.61],
        bold_rows={4, 7, 12, 13, 14},
        highlight_rows={4: SUBTOTAL_HEX, 13: TOTAL_HEX, 14: ACCENT_HEX},
        font_size=7.0,
        source_note="AXP FY2024/FY2025 10-K, Q3 2026 10-Q, internal draft model (Cash Flow Statement tab). Ending Cash ties to Balance Sheet ($0.00 variance).",
    )

    add_heading_1(doc, "Appendix B: Data Sources & References")
    sources_links = [
        ("American Express FY2025 Form 10-K (filed 2026-02-06)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000080/axp-20251231.htm"),
        ("American Express Q3 2026 Form 10-Q (filed 2026-10-23)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000409/axp-20260930.htm"),
        ("American Express 2026 Proxy Statement — Form DEF 14A (filed 2026-03-25)", "https://www.sec.gov/Archives/edgar/data/4962/000110465926034163/tm2519434-8_def14a.htm"),
        ("American Express Q3 2026 Earnings Release — Form 8-K Exhibit 99.1 (filed 2026-10-23)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000405/q326exhibit991.htm"),
        ("American Express October 2026 Monthly Credit Metrics — Form 8-K (filed 2026-11-16)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000434/axp-20261116.htm"),
        ("American Express Senior Notes Issuance — Form 8-K (filed 2026-10-30)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000411/axp-20261030.htm"),
        ("American Express Board Director Notice — Form 8-K (filed 2026-11-25)", "https://www.sec.gov/Archives/edgar/data/4962/000000496226000440/axp-20261125.htm"),
        ("American Express FY2024 Form 10-K (filed 2025-02-07)", "https://www.sec.gov/Archives/edgar/data/4962/000000496225000016/axp-20241231.htm"),
        ("American Express FY2023 Form 10-K (filed 2024-02-09)", "https://www.sec.gov/Archives/edgar/data/4962/000000496224000013/axp-20231231.htm"),
        ("SEC EDGAR XBRL Company Facts API (CIK 0000004962)", "https://data.sec.gov/api/xbrl/companyfacts/CIK0000004962.json"),
        ("American Express Investor Relations Portal", "https://ir.americanexpress.com/"),
        ("NYU Stern — Damodaran Implied U.S. Equity Risk Premium Reference", "https://pages.stern.nyu.edu/~adamodar/"),
    ]
    for label, url in sources_links:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.20)
        p.paragraph_format.space_after = Pt(2.5)
        r_b = p.add_run("• ")
        r_b.font.name = "Calibri"; r_b.font.size = Pt(9); r_b.bold = True; r_b.font.color.rgb = NAVY_RGB
        add_hyperlink(p, label, url)
    add_body(doc, "• Market Data: Yahoo Finance (yfinance) closing prices, 52-week ranges, S&P 500 benchmark (^GSPC), U.S. 10-Year Treasury Yield (^TNX = 4.936%), and peer multiples as of 2026-11-27.", font_size=8.8)

    add_heading_1(doc, "Appendix C: Disclosures & Important Disclaimers (MANDATORY)")
    disclosures = [
        "**Draft Status Notice:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. This document is an unapproved internal equity research draft generated with AI assistance and has not yet been reviewed, verified, or signed off by a licensed research analyst or supervisory analyst.",
        "**Not Investment Advice:** This draft is prepared exclusively for internal institutional research review and does not constitute personalized investment advice, a solicitation, or an offer to buy or sell any security, including American Express Company (NYSE: AXP). Readers should consult qualified financial advisors before making any investment decisions.",
        "**Data Integrity, GAAP vs. Non-GAAP & Assumption Notice:** All historical financial figures are sourced directly from American Express Company's primary SEC EDGAR filings (Forms 10-K, 10-Q, 8-K, and DEF 14A) and verified market feeds as cited herein. GAAP and Non-GAAP metrics (specifically Q3/FY2026 Adjusted EPS excluding the GBTG sale gain net of restructuring) are separated and reconciled explicitly. Stock-Based Compensation is strictly expensed in all GAAP earnings and equity cash flow schedules. All forward financial projections, scenario weights, and TAM approximations represent illustrative draft assumptions ([ASSUMPTION]) subject to human analyst sign-off. Any unverified figure is marked [UNSOURCED].",
        "**Rating Scale Definition:** Buy (>= +15.0% expected 12-month price return), Hold (-10.0% to +15.0% expected 12-month price return), Sell (<= -10.0% expected 12-month price return).",
        "**Analyst Review & Sign-Off Block:** Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Supervisory Review: [SUPERVISORY REVIEW — PENDING]  |  Draft Date: 2026-11-30.",
    ]
    for d_txt in disclosures:
        add_body(doc, d_txt, space_after=4.5, font_size=8.6)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} (Embedded Figures: {fig_counter - 1})")


if __name__ == "__main__":
    build_report()
