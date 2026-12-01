#!/usr/bin/env python3
"""
Assemble the institutional-grade Initiating Coverage Report (.docx) for
CBRE Group, Inc. (NYSE: CBRE) from Task 1–4 deliverables and the LibreOffice-
recalculated canonical Excel model (data_only=True).

Canonical Output:
  research/companies/CBRE/reports/CBRE_Initiation_Report_2026-11-30.docx

Features:
- Dense institutional Calibri layout (0.65" margins, #1F4E79 navy palette)
- Page 1 Initiating Coverage Tear Sheet (Draft banner, Rating Box, Figure 1, 4 bullets, Financial Summary)
- Zero raw markdown tokens (clean rich-text parser for **bold**, *italic*, headings, lists)
- All 20 300 DPI PNG charts embedded cleanly at <= 6.0" width with numbered captions
- All financial & valuation tables pulled live from CBRE_Financial_Model_2026-11-30.xlsx
- Mandatory Appendices: Data Sources & References + Disclosures & Important Disclaimers
"""

from __future__ import annotations

import re
from pathlib import Path

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO_ROOT / "research/companies/CBRE"
MODEL_PATH = COMP_DIR / "models/CBRE_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports/CBRE_Research_Document_2026-11-30.md"
VALUATION_MD = COMP_DIR / "reports/CBRE_Valuation_Analysis_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/CBRE_Initiation_Report_2026-11-30.docx"

# Colors
HEX_NAVY = "1F4E79"
HEX_DARK = "17365D"
HEX_SUBHDR = "D9E1F2"
HEX_ZEBRA = "F5F7FA"
HEX_TOTAL = "BDD7EE"
HEX_BORDER = "BFBFBF"
HEX_RED_BG = "FDECEC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x17, 0x36, 0x5D)
RGB_SLATE = RGBColor(0x55, 0x55, 0x55)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RGB_GREEN = RGBColor(0x1E, 0x7E, 0x34)
RGB_RED = RGBColor(0xB9, 0x1C, 0x1C)
RGB_BLACK = RGBColor(0x11, 0x11, 0x11)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color=HEX_BORDER) -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_inline_runs(p, text: str, base_size: float = 9.5, base_color=RGB_BLACK, base_bold: bool = False) -> None:
    """Parse **bold**, *italic*, and `code` cleanly into native Word runs (zero raw markdown)."""
    # Strip markdown links [label](url) -> label (url)
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", text)
    # Remove backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
    parts = pattern.split(text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith("*") and part.endswith("*"):
            r = p.add_run(part[1:-1])
            r.italic = True
            r.bold = base_bold
        else:
            r = p.add_run(part)
            r.bold = base_bold
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc, title: str, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = RGB_NAVY


def add_sub_heading(doc, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK


def add_body_para(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_runs(p, text, base_size=size)


def add_bullet_para(doc, text: str, bullet: str = "• ", size: float = 9.3, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet)
    rb.font.name = "Calibri"
    rb.font.size = Pt(size)
    rb.font.bold = True
    rb.font.color.rgb = RGB_NAVY
    add_inline_runs(p, text, base_size=size)


def add_styled_table(
    doc,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source_note: str | None = None,
) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.2)
        rc.font.bold = True
        rc.font.color.rgb = RGB_DARK

    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    ncols = len(headers)
    tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=50, bottom=50, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(str(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hl = i in highlight_rows
        is_b = i in bold_rows or is_hl
        bg = HEX_TOTAL if is_hl else (HEX_ZEBRA if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            add_inline_runs(p, str(val), base_size=font_size, base_bold=is_b)

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(6)
        rs = ps.add_run(source_note.replace("`", ""))
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.italic = True
        rs.font.color.rgb = RGB_SLATE


def add_figure(doc, filename: str, fig_num: int, title: str, width_in: float = 5.95) -> None:
    path = CHART_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing chart PNG: {path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(f"Figure {fig_num}: {title}")
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.font.bold = True
    r.font.color.rgb = RGB_DARK

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(6)
    run = p_img.add_run()
    run.add_picture(str(path), width=Inches(width_in))


def extract_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract body text under a markdown '## <heading_prefix>' up to the next '## '."""
    pat = re.compile(rf"^##\s+{re.escape(heading_prefix)}.*$", re.MULTILINE)
    m = pat.search(md_text)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^##\s+", md_text[start:], re.MULTILINE)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_markdown_prose(doc, block: str, skip_tables: bool = True) -> None:
    """Render clean markdown prose (headings, bullets, numbered lists, paragraphs) without raw tokens."""
    lines = block.splitlines()
    in_table = False
    for raw in lines:
        s = raw.strip()
        if not s or s == "---":
            in_table = False
            continue
        if s.startswith("|"):
            in_table = True
            continue
        if in_table and s.startswith("*Sources:"):
            in_table = False
            continue
        in_table = False
        if s.startswith("### "):
            add_sub_heading(doc, s[4:].strip())
        elif s.startswith("#### "):
            add_sub_heading(doc, s[5:].strip())
        elif s.startswith("- ") or s.startswith("* "):
            add_bullet_para(doc, s[2:].strip())
        elif re.match(r"^\d+\.\s+", s):
            txt = re.sub(r"^\d+\.\s+", "", s)
            num = s.split(".", 1)[0]
            add_bullet_para(doc, txt, bullet=f"{num}. ")
        else:
            add_body_para(doc, s)


def fmt_curr(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"(${abs(v):,.0f})" if v < 0 else f"${v:,.0f}"


def fmt_dec(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    v = float(v)
    return f"(${abs(v):,.2f})" if v < 0 else f"${v:,.2f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v)*100:.1f}%"


def fmt_pct2(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{float(v)*100:.2f}%"


def fmt_mult(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "NM")
    return f"{float(v):.1f}x"


def build_docx() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RESEARCH_MD.read_text()

    doc = docx.Document()
    # Configure margins (0.65" all around -> 7.20" usable text width; charts <= 6.0")
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running Header (pages 2+)
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("CBRE Group, Inc. (NYSE: CBRE) — Initiating Coverage | BUY | Target: $177.00 | DRAFT (2026-11-30)")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8)
        hr.font.color.rgb = RGB_SLATE

        # Running Footer (pages 2+)
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fr = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  [ANALYST NAME — REVIEW REQUIRED]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.italic = True
        fr.font.color.rgb = RGB_SLATE

    # ==========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # ==========================================================================
    # Draft Banner
    b_tbl = doc.add_table(rows=1, cols=1)
    b_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    b_cell = b_tbl.rows[0].cells[0]
    b_cell.width = Inches(7.2)
    shade_cell(b_cell, HEX_RED_BG)
    set_cell_margins(b_cell, top=35, bottom=35, left=80, right=80)
    bp = b_cell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | REVIEWER: [ANALYST NAME — REVIEW REQUIRED]")
    br.font.name = "Calibri"
    br.font.size = Pt(8.2)
    br.font.bold = True
    br.font.color.rgb = RGB_RED

    # Masthead Header Table (Title Left | Rating Box Right)
    m_tbl = doc.add_table(rows=1, cols=2)
    m_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    m_tbl.autofit = False
    c_left, c_right = m_tbl.rows[0].cells[0], m_tbl.rows[0].cells[1]
    c_left.width, c_right.width = Inches(4.85), Inches(2.35)
    shade_cell(c_left, HEX_DARK)
    shade_cell(c_right, HEX_NAVY)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=70, bottom=70, left=80, right=100)

    pl = c_left.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = "Calibri", Pt(8.5), True, RGBColor(0x9D, 0xC3, 0xE6)
    r2 = pl.add_run("CBRE Group, Inc. (NYSE: CBRE)\n")
    r2.font.name, r2.font.size, r2.font.bold, r2.font.color.rgb = "Calibri", Pt(17), True, RGB_WHITE
    r3 = pl.add_run("Hyperscaler Critical Infrastructure & Resilient Scale Mispriced as Rate-Sensitive Brokerage\n")
    r3.font.name, r3.font.size, r3.font.italic, r3.font.color.rgb = "Calibri", Pt(9.5), True, RGBColor(0xE2, 0xE8, 0xF0)
    r4 = pl.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  Sector: Commercial Real Estate & Infrastructure Services")
    r4.font.name, r4.font.size, r4.font.color.rgb = "Calibri", Pt(7.8), RGBColor(0xCB, 0xD5, 0xE1)

    pr = c_right.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rt1 = pr.add_run("RATING: BUY\n")
    rt1.font.name, rt1.font.size, rt1.font.bold, rt1.font.color.rgb = "Calibri", Pt(14), True, RGBColor(0x86, 0xEF, 0xAC)
    rt2 = pr.add_run(f"12M Target Price: ${ws_val['C25'].value:.2f}\n")
    rt2.font.name, rt2.font.size, rt2.font.bold, rt2.font.color.rgb = "Calibri", Pt(11.5), True, RGB_WHITE
    rt3 = pr.add_run(
        f"Current Price: ${ws_val['C7'].value:.2f}\n"
        f"Implied Return: +{ws_val['G25'].value*100:.1f}%\n"
        f"52W Range: $121.44 – $174.27"
    )
    rt3.font.name, rt3.font.size, rt3.font.color.rgb = "Calibri", Pt(8.5), RGB_WHITE

    # Compact Market & Valuation Strip on Page 1
    strip_hdrs = ["Market Cap", "Enterprise Value*", "Corp. Net Debt", "Net Leverage", "WACC / g", "FY27E Core P/E", "EV / LTM Core EB"]
    strip_vals = [[
        f"${ws_val['C9'].value/1000:.2f}B",
        f"${ws_val['C15'].value/1000:.2f}B",
        f"${ws_bs['F49'].value/1000:.2f}B",
        f"{ws_bs['F50'].value:.2f}x",
        f"{ws_wacc['C30'].value*100:.2f}% / {ws_dcf['C7'].value*100:.2f}%",
        f"{ws_comp['M6'].value:.1f}x",
        f"{ws_comp['L7'].value:.1f}x",
    ]]
    add_styled_table(doc, strip_hdrs, strip_vals, col_widths=[1.02]*7, right_align_from=0, bold_rows={0}, font_size=8.0)

    # Figure 1 on Page 1 (compact 4.65" width so all 8 financial summary rows + footnote fit cleanly on Page 1!)
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(2)
    p_f1.paragraph_format.space_after = Pt(2)
    p_f1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_performance_5y.png"), width=Inches(4.65))

    # 4 Quantified Square Bullets on Page 1
    p1_bullets = [
        "**Initiate Coverage at BUY with $177.00 12M Target (+26.6% Upside):** Trading -19.8% below its 52-week high ($174.27) as the US 10Y Treasury climbed to 4.94%, CBRE is mispriced at 11.7x LTM Core EBITDA ($3,902M) and 15.5x FY27E Core EPS ($9.03) — below slower-growing infrastructure engineering peers (ACM 13.7x, J 13.4x).",
        "**Hyperscaler Critical Infrastructure Reaching ~$7.0B Scale by FY27E:** Critical Infrastructure Services surged +73% YoY in 9M 2026 ($1,998M) post-Pearce ($1.19B); adding London-based Onnec (~$610M initial cash, Oct 2026) drives ~$4.5B Critical Infrastructure and nearly $7.0B enterprise-wide infrastructure revenue in FY27E.",
        "**Resilient Mix (>60% SOP) + Advisory Capital Markets Recovery & GAAP Margin Convergence:** Resilient contractual businesses generate ~78% of gross revenue, while Advisory Sales (+29% 9M26) and Leasing (+16%) accelerated. As Telford ($300M LTM) and pension ($147M FY25) drags roll off, GAAP EBIT margin expands from 4.3% (FY25A) to 7.7% (FY30E) with SBC strictly expensed.",
        "**Fortress BBB+ Balance Sheet & Accretive Capital Allocation:** Excluding matched $936M GSE warehouse lines, Corporate Net Debt is just $5,295M (1.36x LTM Core EBITDA; $5.0B liquidity), funding $1,158M of 9M 2026 buybacks ($3.70B remaining) and $7.2B projected FY26E–FY30E share repurchases."
    ]
    for b in p1_bullets:
        add_bullet_para(doc, b, bullet="■ ", size=8.4, space_after=2.2)

    # Compact Page 1 Financial Summary Table (FY24A, FY25A, LTM Q3 26, FY26E, FY27E, FY28E)
    p1_cols = [4, 5, 6, 7, 8, 9]
    p1_hdrs = ["Financial Summary ($M, except EPS)", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Consolidated GAAP Revenue"] + [fmt_curr(ws_is.cell(6, c).value) for c in p1_cols],
        ["Net Revenue (ex-Pass-Through)"] + [fmt_curr(ws_is.cell(40, c).value) for c in p1_cols],
        ["GAAP Operating Income (EBIT)"] + [fmt_curr(ws_is.cell(20, c).value) for c in p1_cols],
        ["Core EBITDA (Non-GAAP Memo)"] + [fmt_curr(ws_is.cell(45, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_dec(ws_is.cell(37, c).value) for c in p1_cols],
        ["Core Diluted EPS (Non-GAAP, $)"] + [fmt_dec(ws_is.cell(50, c).value) for c in p1_cols],
        ["Standard Levered FCF (CFO - CapEx)"] + [fmt_curr(ws_cf.cell(17, c).value) for c in p1_cols],
        ["Corp. Net Debt / Core EBITDA"] + [f"{ws_bs.cell(50, c).value:.2f}x" for c in p1_cols],
    ]
    add_styled_table(
        doc, p1_hdrs, p1_rows,
        col_widths=[2.40, 0.80, 0.80, 0.80, 0.80, 0.80, 0.80],
        bold_rows={0, 3, 5}, highlight_rows={5}, font_size=7.6,
        source_note="*EV excludes $936M GSE warehouse lines, $2,553M operating leases & $913M unconsolidated equity investments. Sources: CBRE 10-K/10-Q, Model [ASSUMPTION FY26E-28E]."
    )

    # ==========================================================================
    # SECTION 1: INVESTMENT THESIS & EXECUTIVE SUMMARY
    # ==========================================================================
    add_section_heading(doc, "1. Executive Summary & Investment Thesis", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "Executive Summary"))
    add_figure(doc, "chart_32_valuation_football_field.png", 2, "CBRE Multi-Methodology Valuation Football Field vs. Current ($139.80) & Target ($177.00)")

    # ==========================================================================
    # SECTION 2: COMPANY OVERVIEW & ACCOUNTING PRECISION
    # ==========================================================================
    add_section_heading(doc, "2. Company Overview & CRE Services Accounting Architecture", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "1. Company Overview"))

    # Segment Table directly from Excel
    seg_hdrs = ["Operating Segment ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2030E"]
    s_cols = [3, 4, 5, 6, 7, 8, 11]
    seg_rows = [
        ["Building Operations & Experience (BOE)"] + [fmt_curr(ws_rev.cell(8, c).value) for c in s_cols],
        ["Advisory Services"] + [fmt_curr(ws_rev.cell(6, c).value) for c in s_cols],
        ["Project Management (Turner & Townsend)"] + [fmt_curr(ws_rev.cell(10, c).value) for c in s_cols],
        ["Real Estate Investments (REI)"] + [fmt_curr(ws_rev.cell(12, c).value) for c in s_cols],
        ["Corporate, Other & Eliminations"] + [fmt_curr(ws_rev.cell(14, c).value) for c in s_cols],
        ["Total Consolidated GAAP Revenue"] + [fmt_curr(ws_rev.cell(15, c).value) for c in s_cols],
        ["Less: Pass-Through Subcontractor Costs"] + [fmt_curr(ws_rev.cell(25, c).value) for c in s_cols],
        ["Net Revenue (ex-Pass-Through)"] + [fmt_curr(ws_rev.cell(26, c).value) for c in s_cols],
    ]
    add_styled_table(
        doc, seg_hdrs, seg_rows,
        col_widths=[2.30, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70, 0.70],
        bold_rows={5, 7}, highlight_rows={5, 7}, font_size=7.7,
        caption="Table 1: CBRE Revenue Model by Operating Segment & Net Revenue Bridge (FY23A–FY30E)",
        source_note="Sources: CBRE FY25 10-K Note 18, Q3 2026 10-Q Note 14, Financial Model [ASSUMPTION FY26E–FY30E]."
    )
    add_figure(doc, "chart_03_revenue_by_product_stacked_area.png", 3, "Revenue by Operating Segment — Stacked Area (FY23A–FY30E)")
    add_figure(doc, "chart_04_revenue_by_geography_stacked_bar.png", 4, "Revenue by Geography — Stacked Bar (FY22A–FY30E)")
    add_figure(doc, "chart_07_pass_through_vs_net_revenue_margins.png", 5, "Pass-Through Subcontractor Accounting & Gross vs. Net Revenue Margins")

    # ==========================================================================
    # SECTION 3: COMPANY HISTORY & M&A TRANSFORMATION
    # ==========================================================================
    add_section_heading(doc, "3. Company History & Strategic Transformation", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "2. Company History"))
    add_figure(doc, "chart_05_resilient_vs_transactional_mix.png", 6, "Resilient vs. Transactional Revenue Mix & 9M 2026 Growth by Business Line")

    # ==========================================================================
    # SECTION 4: MANAGEMENT TEAM & CORPORATE GOVERNANCE
    # ==========================================================================
    add_section_heading(doc, "4. Management Team & Corporate Governance", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "3. Management Team"))

    # Executive Comp & Ownership Summary Table (2026 DEF 14A)
    gov_hdrs = ["Executive Officer", "Title", "FY25 Total Comp.", "Beneficial Shares", "Ownership Req."]
    gov_rows = [
        ["Robert E. Sulentic", "Chair, President & CEO", "$24.33M", "1,065,773", "6x Base Salary"],
        ["Vikram Kohli", "COO & CEO, Advisory Services", "$9.72M", "49,929", "3x Base Salary"],
        ["Emma E. Giamartino", "CFO & Chief Investment Officer", "$7.39M", "32,780", "3x Base Salary"],
        ["Jamie Hodari", "CEO, BOE & Chief Commercial Officer", "$6.97M", "1,617", "3x Base Salary"],
        ["Chad J. Doellinger", "Chief Legal & Administrative Officer", "$4.46M", "8,302", "3x Base Salary"],
        ["All Officers & Directors (15)", "Board & Executive Group (8/10 Indep.)", "—", "1,336,985 (~0.46%)", "Strict No-Pledge"],
    ]
    add_styled_table(
        doc, gov_hdrs, gov_rows, col_widths=[1.65, 2.15, 1.05, 1.25, 1.10],
        right_align_from=2, bold_rows={0, 5}, highlight_rows={5}, font_size=8.0,
        caption="Table 2: Named Executive Officer Compensation & Ownership Alignment (2026 DEF 14A)",
        source_note="Source: CBRE Group, Inc. 2026 Definitive Proxy Statement (Form DEF 14A, filed 2026-04-03, pp. 8, 66, 95)."
    )

    # ==========================================================================
    # SECTION 5: PRODUCTS, SERVICES & SEGMENT DEEP DIVE
    # ==========================================================================
    add_section_heading(doc, "5. Products, Services & Segment Performance Deep Dive", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "4. Products"))
    add_figure(doc, "chart_06_critical_infrastructure_growth.png", 7, "Hyperscaler Critical Infrastructure & Enterprise Infrastructure Trajectory (FY27E ~$7.0B)")
    add_figure(doc, "chart_08_segment_operating_profit_mix.png", 8, "Segment Operating Profit (SOP) Progression Across All Four Segments")
    add_figure(doc, "chart_14_rei_aum_and_dev_pipeline.png", 9, "Real Estate Investments (REI): $155.5B AUM Mix & Real Estate Disposition Gains")

    # ==========================================================================
    # SECTION 6: CUSTOMERS, GO-TO-MARKET, INDUSTRY & COMPETITIVE LANDSCAPE
    # ==========================================================================
    add_section_heading(doc, "6. Customers, Go-to-Market & Industry Dynamics", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "5. Customers"))
    add_sub_heading(doc, "Industry Structure, Rate Cycle & Secular Tailwinds")
    render_markdown_prose(doc, extract_md_section(res_md, "6. Industry Overview"))
    add_figure(doc, "chart_15_interest_rate_vs_cbre_price.png", 10, "Macro Rate Dislocation: CBRE Stock Price vs. US 10-Year Treasury Yield (2023–2026)")

    add_section_heading(doc, "7. Competitive Landscape & Market Opportunity (TAM)", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "7. Competitive Landscape"))
    add_sub_heading(doc, "Total Addressable Market (TAM / SAM / SOM)")
    render_markdown_prose(doc, extract_md_section(res_md, "8. Market Opportunity"))

    # ==========================================================================
    # SECTION 8: FINANCIAL ANALYSIS, PROJECTIONS & BALANCE SHEET
    # ==========================================================================
    add_section_heading(doc, "8. Historical Financial Analysis & 5-Year Projections (FY2026E–FY2030E)", page_break=True)
    add_body_para(
        doc,
        "Our integrated 3-statement financial model projects CBRE's operating performance across FY2026E–FY2030E driven by bottom-up segment growth assumptions, explicit pass-through vs. direct service delivery cost modeling, full expensing of stock-based compensation ($209M–$273M/yr), and strict balance-sheet cash flow linkages (Balance Sheet Check = $0.00 across Bear, Base, and Bull scenarios). In our Base Case, consolidated revenue compounds at a **9.9% FY25A–FY30E CAGR** (from $40,550M to $65,044M), while GAAP Operating Income (EBIT) expands at a **23.5% CAGR** (from $1,753M / 4.3% margin to $5,033M / 7.7% margin; 13.0% on Net Revenue) as temporary Telford fire-safety, UK pension, and transformation charges roll off and Critical Infrastructure + Advisory Capital Markets scale."
    )

    # Full Income Statement Table (FY22A..FY30E — 9 annual cols + LTM? Use 8 key cols to keep font crisp!)
    is_cols = [2, 3, 4, 5, 7, 8, 9, 11]  # FY22A, FY23A, FY24A, FY25A, FY26E, FY27E, FY28E, FY30E
    is_hdrs = ["Income Statement ($M, except EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    is_rows = [
        ["Total Revenue"] + [fmt_curr(ws_is.cell(6, c).value) for c in is_cols],
        ["  YoY Revenue Growth %"] + ["—" if c == 2 else fmt_pct(ws_is.cell(7, c).value) for c in is_cols],
        ["Cost of Revenue (incl. Pass-Through)"] + [fmt_curr(ws_is.cell(10, c).value) for c in is_cols],
        ["Operating, Admin & Other (incl. SBC)"] + [fmt_curr(ws_is.cell(14, c).value) for c in is_cols],
        ["Depreciation & Amortization"] + [fmt_curr(ws_is.cell(16, c).value) for c in is_cols],
        ["Gain on Disposition of Real Estate"] + [fmt_curr(ws_is.cell(19, c).value) for c in is_cols],
        ["Operating Income (GAAP EBIT)"] + [fmt_curr(ws_is.cell(20, c).value) for c in is_cols],
        ["  GAAP EBIT Margin % (Gross / Net)"] + [f"{ws_is.cell(21,c).value*100:.1f}%/{ws_is.cell(22,c).value*100:.1f}%" for c in is_cols],
        ["Interest Expense, Net"] + [fmt_curr(ws_is.cell(25, c).value) for c in is_cols],
        ["Pre-Tax Income (EBT)"] + [fmt_curr(ws_is.cell(27, c).value) for c in is_cols],
        ["Provision for Income Taxes"] + [fmt_curr(ws_is.cell(28, c).value) for c in is_cols],
        ["Net Income Attributable to CBRE"] + [fmt_curr(ws_is.cell(32, c).value) for c in is_cols],
        ["Weighted-Avg Diluted Shares (M)"] + [f"{ws_is.cell(35, c).value:.1f}" for c in is_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_dec(ws_is.cell(37, c).value) for c in is_cols],
        ["Memo: GAAP EBITDA"] + [fmt_curr(ws_is.cell(41, c).value) for c in is_cols],
        ["Memo: Core EBITDA (Non-GAAP)"] + [fmt_curr(ws_is.cell(45, c).value) for c in is_cols],
        ["Memo: Core Diluted EPS (Non-GAAP)"] + [fmt_dec(ws_is.cell(50, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, is_hdrs, is_rows,
        col_widths=[2.00, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        bold_rows={0, 6, 11, 13, 15, 16}, highlight_rows={6, 13, 16}, font_size=7.2,
        caption="Table 3: Consolidated Income Statement & Non-GAAP Core Reconciliation (FY22A–FY30E)",
        source_note="Sources: CBRE FY23 & FY25 Form 10-K, Q3 2026 Form 10-Q, Financial Model (`Income Statement` tab) [ASSUMPTION FY26E–FY30E]."
    )
    add_figure(doc, "chart_02_revenue_and_growth_trajectory.png", 11, "Consolidated GAAP Revenue vs. Net Revenue & YoY Growth (FY22A–FY30E)")
    add_figure(doc, "chart_09_ebit_ebitda_margin_expansion.png", 12, "GAAP EBIT, GAAP EBITDA & Core EBITDA Margin Convergence (FY22A–FY30E)")
    add_figure(doc, "chart_10_gaap_vs_core_eps_trajectory.png", 13, "GAAP vs. Core Diluted EPS Compounding & Share Count Shrinkage (FY22A–FY30E)")

    # Cash Flow & Balance Sheet Tables
    cf_hdrs = ["Cash Flow & Capital Allocation ($M)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY30E"]
    cf_rows = [
        ["Consolidated Net Income"] + [fmt_curr(ws_cf.cell(6, c).value) for c in is_cols],
        ["Depreciation & Amortization"] + [fmt_curr(ws_cf.cell(7, c).value) for c in is_cols],
        ["Stock-Based Compensation"] + [fmt_curr(ws_cf.cell(8, c).value) for c in is_cols],
        ["Operating Cash Flow (CFO)"] + [fmt_curr(ws_cf.cell(15, c).value) for c in is_cols],
        ["Capital Expenditures"] + [fmt_curr(ws_cf.cell(21, c).value) for c in is_cols],
        ["Standard Levered FCF (CFO - CapEx)"] + [fmt_curr(ws_cf.cell(17, c).value) for c in is_cols],
        ["Management FCF (CFO + RE Gain - CapEx)"] + [fmt_curr(ws_cf.cell(18, c).value) for c in is_cols],
        ["M&A Cash Outlays (Net of Cash Acq.)"] + [fmt_curr(ws_cf.cell(22, c).value) for c in is_cols],
        ["Share Repurchases"] + [fmt_curr(ws_cf.cell(29, c).value) for c in is_cols],
        ["Ending Cash & Restricted Cash"] + [fmt_curr(ws_cf.cell(33, c).value) for c in is_cols],
    ]
    add_styled_table(
        doc, cf_hdrs, cf_rows,
        col_widths=[2.00, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        bold_rows={3, 5, 9}, highlight_rows={5}, font_size=7.3,
        caption="Table 4: Consolidated Cash Flow Statement & Capital Allocation Summary (FY22A–FY30E)",
        source_note="Sources: CBRE FY23 & FY25 Form 10-K, Financial Model (`Cash Flow Statement` tab) [ASSUMPTION FY26E–FY30E]."
    )

    bs_cols = [3, 4, 5, 6, 7, 8, 9, 11]  # FY23A, FY24A, FY25A, Q3 26A, FY26E, FY27E, FY28E, FY30E
    bs_hdrs = ["Balance Sheet & Credit ($M)", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY30E"]
    bs_rows = [
        ["Cash & Cash Equivalents (Unrestricted)"] + [fmt_curr(ws_bs.cell(7, c).value) for c in bs_cols],
        ["Accounts Receivable, Net"] + [fmt_curr(ws_bs.cell(9, c).value) for c in bs_cols],
        ["Warehouse Receivables (Agency Loans)"] + [fmt_curr(ws_bs.cell(10, c).value) for c in bs_cols],
        ["Goodwill & Intangible Assets, Net"] + [fmt_curr((ws_bs.cell(15, c).value or 0) + (ws_bs.cell(16, c).value or 0)) for c in bs_cols],
        ["Investments in Unconsolidated Subs"] + [fmt_curr(ws_bs.cell(18, c).value) for c in bs_cols],
        ["Total Assets"] + [fmt_curr(ws_bs.cell(22, c).value) for c in bs_cols],
        ["Warehouse Lines of Credit (Excluded)"] + [fmt_curr(ws_bs.cell(29, c).value) for c in bs_cols],
        ["Corporate Gross Debt (ST + LT Corp.)"] + [fmt_curr(ws_bs.cell(48, c).value) for c in bs_cols],
        ["Total Liabilities"] + [fmt_curr(ws_bs.cell(37, c).value) for c in bs_cols],
        ["Redeemable NCI (Mezzanine — T&T Put)"] + [fmt_curr(ws_bs.cell(39, c).value) for c in bs_cols],
        ["Total CBRE Stockholders' Equity"] + [fmt_curr(ws_bs.cell(43, c).value) for c in bs_cols],
        ["Permanent Non-Controlling Interests"] + [fmt_curr(ws_bs.cell(44, c).value) for c in bs_cols],
        ["Corporate Net Debt (Ex-Warehouse)"] + [fmt_curr(ws_bs.cell(49, c).value) for c in bs_cols],
        ["Net Leverage (Net Debt / Core EBITDA)"] + [f"{ws_bs.cell(50, c).value:.2f}x" for c in bs_cols],
        ["Balance Sheet Check (Assets - L&E)"] + [fmt_dec(ws_bs.cell(47, c).value) for c in bs_cols],
    ]
    add_styled_table(
        doc, bs_hdrs, bs_rows,
        col_widths=[2.00, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65, 0.65],
        bold_rows={5, 7, 8, 10, 12, 13, 14}, highlight_rows={5, 12, 14}, font_size=7.2,
        caption="Table 5: Consolidated Balance Sheet & Corporate Leverage Profile (FY23A–FY30E)",
        source_note="Sources: CBRE FY25 10-K, Q3 2026 10-Q (as of Sep 30, 2026), Financial Model (`Balance Sheet` tab; Balance Check = $0.00 every period)."
    )
    add_figure(doc, "chart_11_fcf_and_capital_allocation.png", 14, "Free Cash Flow Generation & Balanced Capital Allocation (FY22A–FY30E)")
    add_figure(doc, "chart_12_corporate_debt_vs_warehouse_lines.png", 15, "Corporate Financial Debt vs. Excluded Warehouse Lines/Leases & Net Leverage")
    add_figure(doc, "chart_13_debt_maturity_profile.png", 16, "Investment-Grade (BBB+) Pro Forma Debt Maturity Ladder (Incl. Nov 5, 2026 $1.0B Notes)")

    # ==========================================================================
    # SECTION 9: VALUATION ANALYSIS (WACC, DCF, SENSITIVITY, COMPS, SCENARIOS)
    # ==========================================================================
    add_section_heading(doc, "9. Valuation Analysis: DCF, Comparable Companies & Scenarios", page_break=True)
    add_body_para(
        doc,
        "We derive our **12-month Price Target of $177.00** (rounded from $177.23; **+26.6%** implied upside; **BUY** rating) by blending **65% Intrinsic DCF** (50% Perpetuity Growth at 9.89% WACC & 2.75% terminal growth; 15% Exit Multiple at 12.5x FY30E GAAP EBITDA discounted strictly at EOY t=5.0) and **35% Relative Trading Comps** (20% EV/FY27E Core EBITDA at 8-peer median 13.0x; 15% FY27E Core P/E at 18.5x quality-leader benchmark). Stock-based compensation is strictly expensed in GAAP EBIT and DCF UFCF, while matched GSE warehouse lines ($936M) and operating lease liabilities ($2,553M) are excluded from corporate debt."
    )

    # Valuation Reconciliation Table
    val_hdrs = ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Wtd Base", "Implied Ret."]
    val_rows = []
    for r in range(19, 24):
        val_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_dec(ws_val.cell(r, 2).value),
            fmt_dec(ws_val.cell(r, 3).value),
            fmt_dec(ws_val.cell(r, 4).value),
            fmt_pct(ws_val.cell(r, 5).value),
            fmt_dec(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    val_rows.append(["Blended 12-Month Target (Raw)", fmt_dec(ws_val["B24"].value), fmt_dec(ws_val["C24"].value), fmt_dec(ws_val["D24"].value), "100.0%", fmt_dec(ws_val["F24"].value), f"{ws_val['G24'].value*100:+.1f}%"])
    val_rows.append(["Official 12-Month Target (Rounded) — BUY", fmt_dec(ws_val["B25"].value), fmt_dec(ws_val["C25"].value), fmt_dec(ws_val["D25"].value), "BUY", fmt_dec(ws_val["C25"].value), f"{ws_val['G25'].value*100:+.1f}%"])
    add_styled_table(
        doc, val_hdrs, val_rows, col_widths=[2.50, 0.78, 0.78, 0.78, 0.72, 0.82, 0.82],
        bold_rows={5, 6}, highlight_rows={6}, font_size=7.8,
        caption="Table 6: Multi-Methodology Valuation Reconciliation & 12-Month Price Target",
        source_note="Source: CBRE_Financial_Model_2026-11-30.xlsx (`Valuation Summary` tab). Current Price = $139.80 (2026-11-27 close)."
    )

    # WACC & DCF UFCF Table
    wacc_hdrs = ["WACC Build Component", "Value", "DCF Valuation Bridge (Perpetuity | Exit)", "Perp. ($M)", "Exit ($M)"]
    wacc_rows = [
        ["Risk-Free Rate (US 10Y ^TNX, 2026-11-27)", fmt_pct2(ws_wacc["C6"].value), "PV of Explicit 5Y UFCFs (Mid-Year)", fmt_curr(ws_dcf["C31"].value), fmt_curr(ws_dcf["D31"].value)],
        ["5Y Monthly Equity Beta (CBRE vs. ^GSPC)", f"{ws_wacc['C7'].value:.2f}", "PV of Terminal Value (4.5y Perp / 5.0y Exit)", fmt_curr(ws_dcf["C35"].value), fmt_curr(ws_dcf["D35"].value)],
        ["Equity Risk Premium (ERP) / Cost of Equity", f"5.00% / {ws_wacc['C9'].value*100:.2f}%", "Implied Enterprise Value (EV)", fmt_curr(ws_dcf["C36"].value), fmt_curr(ws_dcf["D36"].value)],
        ["Pre-Tax Kd (BBB+ Nov '26 Notes) / After-Tax Kd", f"5.75% / {ws_wacc['C14'].value*100:.2f}%", "Less: Corp. Gross Debt (ex-Warehouse)", fmt_curr(ws_dcf["C39"].value), fmt_curr(ws_dcf["D39"].value)],
        ["Gross Capitalization Weights (Equity / Debt)", f"{ws_wacc['C23'].value*100:.1f}% / {ws_wacc['C24'].value*100:.1f}%", "Less: Total NCI (Redeemable + Perm.)", fmt_curr(ws_dcf["C41"].value), fmt_curr(ws_dcf["D41"].value)],
        ["Weighted Average Cost of Capital (WACC)", fmt_pct2(ws_wacc["C30"].value), "Plus: Unrestricted Cash & Uncons. Eq. Inv.", fmt_curr(ws_dcf["C42"].value + ws_dcf["C43"].value), fmt_curr(ws_dcf["D42"].value + ws_dcf["D43"].value)],
        ["Terminal Growth g / Exit Multiple", f"{ws_dcf['C7'].value*100:.2f}% / {ws_dcf['C8'].value:.1f}x", "Implied Equity Value ($M)", fmt_curr(ws_dcf["C44"].value), fmt_curr(ws_dcf["D44"].value)],
        ["TV % of EV (Diagnostic Disclosure)", f"{ws_dcf['C37'].value*100:.1f}% / {ws_dcf['D37'].value*100:.1f}%", "Implied Share Price (290.53M Shares)", fmt_dec(ws_dcf["C46"].value), fmt_dec(ws_dcf["D46"].value)],
    ]
    add_styled_table(
        doc, wacc_hdrs, wacc_rows, col_widths=[2.15, 0.95, 2.30, 0.90, 0.90],
        right_align_from=1, bold_rows={5, 7}, highlight_rows={5, 7}, font_size=7.6,
        caption="Table 7: WACC Build & Complete DCF Enterprise-to-Equity Valuation Bridge",
        source_note="Source: CBRE_Financial_Model_2026-11-30.xlsx (`WACC` & `DCF` tabs). Perpetuity TV implies conservative 10.7x FY30E GAAP EBITDA exit multiple."
    )

    add_figure(doc, "chart_18_dcf_ufcf_and_ev_bridge.png", 17, "Base Case DCF Enterprise-to-Equity Bridge Waterfall ($173.62/sh)")
    add_figure(doc, "chart_28_dcf_sensitivity_heatmap.png", 18, "5×5 Live DCF Sensitivity Heatmap: WACC × Terminal Growth Rate (g)")

    # Comparable Companies Table
    comp_hdrs = ["Company (Ticker)", "Price", "Mkt Cap", "EV ($M)", "LTM Rev", "LTM EB", "EB Mgn", "EV/EB", "Fwd P/E"]
    comp_rows = []
    for r in [6, 7, 9, 10, 11, 12, 13, 14, 15, 16, 19, 20, 21]:
        lbl = str(ws_comp.cell(r, 1).value).replace("  Memo: ", "")
        if r in (19, 20, 21):
            comp_rows.append([lbl, "—", "—", "—", "—", "—", fmt_pct(ws_comp.cell(r, 9).value), fmt_mult(ws_comp.cell(r, 12).value), fmt_mult(ws_comp.cell(r, 13).value)])
        else:
            comp_rows.append([
                lbl, fmt_dec(ws_comp.cell(r, 3).value), fmt_curr(ws_comp.cell(r, 4).value), fmt_curr(ws_comp.cell(r, 5).value),
                fmt_curr(ws_comp.cell(r, 6).value), fmt_curr(ws_comp.cell(r, 8).value), fmt_pct(ws_comp.cell(r, 9).value),
                fmt_mult(ws_comp.cell(r, 12).value), fmt_mult(ws_comp.cell(r, 13).value)
            ])
    add_styled_table(
        doc, comp_hdrs, comp_rows,
        col_widths=[2.00, 0.65, 0.72, 0.72, 0.72, 0.65, 0.58, 0.58, 0.58],
        bold_rows={0, 1, 11}, highlight_rows={0, 11}, font_size=7.3,
        caption="Table 8: Global Commercial Real Estate & Infrastructure Consulting Peer Comparables (2026-11-27)",
        source_note="Sources: CBRE Financial Model (`Comparable Companies` tab); Yahoo Finance closing prices & FY27E consensus (2026-11-27)."
    )
    add_figure(doc, "chart_16_peer_ev_ebitda_comparison.png", 19, "Peer Valuation Benchmark: EV / LTM EBITDA (CBRE Core 11.7x vs. 13.0x Median)")
    add_figure(doc, "chart_17_peer_fwd_pe_and_margin_scatter.png", 20, "Peer Relative Matrix: Forward P/E vs. EBITDA Margin Positioning")

    # Scenario Table
    sc_hdrs = ["Scenario", "Prob.", "FY30E Rev", "FY30E EBIT", "DCF Perp", "Blended Val", "Wtd Val", "Implied Ret."]
    sc_rows = []
    for r in [30, 31, 32, 33]:
        sc_rows.append([
            str(ws_val.cell(r, 1).value),
            fmt_pct(ws_val.cell(r, 2).value),
            fmt_curr(ws_val.cell(r, 3).value),
            fmt_curr(ws_val.cell(r, 4).value),
            fmt_dec(ws_val.cell(r, 5).value),
            fmt_dec(ws_val.cell(r, 6).value),
            fmt_dec(ws_val.cell(r, 7).value),
            f"{ws_val.cell(r, 8).value*100:+.1f}%",
        ])
    add_styled_table(
        doc, sc_hdrs, sc_rows,
        col_widths=[1.85, 0.58, 0.85, 0.85, 0.78, 0.80, 0.75, 0.74],
        bold_rows={1, 3}, highlight_rows={3}, font_size=7.6,
        caption="Table 9: Bear / Base / Bull Scenario Analysis & Probability-Weighted Expected Value",
        source_note="Source: CBRE_Financial_Model_2026-11-30.xlsx (`Scenarios` & `Valuation Summary` tabs; Balance Check = $0.00 in all 3 cases)."
    )

    # ==========================================================================
    # SECTION 10: RISK ASSESSMENT
    # ==========================================================================
    add_section_heading(doc, "10. Comprehensive Risk Assessment", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "9. Risk Assessment"))

    # ==========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # ==========================================================================
    add_section_heading(doc, "Appendix A: Primary Data Sources & References", page_break=True)
    render_markdown_prose(doc, extract_md_section(res_md, "10. Data Sources"))

    # ==========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # ==========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers", page_break=False)
    disclaimers = [
        "**Draft Status & Internal Analyst Review Requirement:** This initiating coverage report and accompanying financial model (`CBRE_Financial_Model_2026-11-30.xlsx`) are staged exclusively as **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY**. All forward financial projections, operating margins, WACC inputs, valuation weights, and scenario probabilities represent analyst estimates tagged `[ASSUMPTION]` and require independent verification and formal sign-off by `[ANALYST NAME — REVIEW REQUIRED]` prior to any external publication or distribution.",
        "**Not Investment Advice:** Nothing in this document constitutes personalized investment advice, a fiduciary recommendation, or an offer or solicitation to buy, sell, or hold securities of CBRE Group, Inc. (`NYSE: CBRE`) or any comparable company mentioned herein. Institutional and retail investors must conduct their own independent due diligence and consult licensed financial, legal, and tax advisors.",
        "**Standardized Rating System Definitions:** Our coverage universe utilizes a three-tier absolute 12-month expected total return rating scale: **BUY** (`>= +15.0%` expected 12-month total return), **HOLD** (`-10.0%` to `+15.0%`), and **SELL** (`<= -10.0%`). Ratings are subject to revision upon material earnings releases, capital allocation events, macroeconomic regime shifts, or thesis-killer triggers.",
        "**GAAP vs. Non-GAAP Reconciliation Notice:** Historical financial statements conform strictly to U.S. GAAP per CBRE Group, Inc.'s audited SEC Form 10-K and Form 10-Q filings. Non-GAAP management metrics (Core EBITDA, Core Adjusted Net Income, Core Diluted EPS, and Management Free Cash Flow) are presented exclusively as clearly labeled supplemental memos to facilitate peer comparison and are reconciled to U.S. GAAP. Stock-Based Compensation is strictly expensed in GAAP EBIT and DCF Unlevered Free Cash Flow.",
        "**Data Integrity & Timeliness:** All SEC EDGAR filings (CIK `0001138118`) and Yahoo Finance market/peer feeds were retrieved and deterministically verified as of November 30, 2026 (using November 27, 2026 NYSE closing market prices). Neither the authors nor the research harness hold any personal equity or derivative positions in CBRE Group, Inc."
    ]
    for d in disclaimers:
        add_body_para(doc, d, space_after=5.0, size=8.8)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved DOCX: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
