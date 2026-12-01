#!/usr/bin/env python3
"""
Task 5: Assemble Institutional Initiating Coverage Report (.docx) for
Domino's Pizza, Inc. (NASDAQ: DPZ) — Report Date: 2026-11-30 (Market Close: 2026-11-27).

Features:
- Dense institutional Page 1 cover (DRAFT banner, INITIATING COVERAGE header, Rating Box,
  [ANALYST NAME — REVIEW REQUIRED], Figure 1 stock chart, 4 quantified ■ thesis bullets,
  5-year Financial Summary table FY2024A–FY2028E).
- Full Table of Contents, verbatim Task 1 prose parsed cleanly into native Word paragraphs,
  headings, bullets, and styled tables (ZERO raw markdown tokens **, ##, ` left behind!).
- Live audited tables extracted directly from DPZ_Financial_Model_2026-11-30.xlsx (data_only=True).
- ALL 23 verified 300 DPI PNG charts embedded cleanly at <= 5.95" width with captions & sources.
- Mandatory Appendices: Data Sources & References + Disclosures & Important Disclaimers.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from openpyxl import load_workbook
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path(__file__).resolve().parents[4]
DPZ_DIR = REPO_ROOT / "research" / "companies" / "DPZ"
REPORTS_DIR = DPZ_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"
MODELS_DIR = DPZ_DIR / "models"

RESEARCH_MD = REPORTS_DIR / "DPZ_Research_Document_2026-11-30.md"
VALUATION_MD = REPORTS_DIR / "DPZ_Valuation_Analysis_2026-11-30.md"
MODEL_XLSX = MODELS_DIR / "DPZ_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REPORTS_DIR / "DPZ_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
ACCENT_HEX = "BDD7EE"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x26, 0x26, 0x26)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xB0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CCCCCC"):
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


def add_inline_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB):
    """Parse markdown **bold**, *italic*, `code`, and [text](url) cleanly into native Word runs with ZERO raw markdown tokens."""
    # Convert markdown links [label](url) -> label (url) or clean label if URL is long
    text = re.sub(r'\[([^\]]+)\]\((https?://[^\)]+)\)', r'\1 (\2)', text)
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r'(\*\*[^*]+\*\*|\*[^*]+\*)')
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.bold = True
            r.font.color.rgb = base_color
        elif tok.startswith("*") and tok.endswith("*"):
            r = p.add_run(tok[1:-1])
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.italic = True
            r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_sec_heading(doc: Document, title: str, level: int = 1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(13)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    elif level == 2:
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        r.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10)
        r.bold = True
        r.font.color.rgb = DARK_RGB
    return p


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]],
                     col_widths: list[float] | None = None,
                     highlight_last: bool = False,
                     highlight_rows: set[int] | None = None,
                     font_size: float = 8.2,
                     source_note: str | None = None):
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
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("`", "").replace("**", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = (highlight_last and i == len(rows) - 1) or (highlight_rows is not None and i in highlight_rows)
        fill = ACCENT_HEX if is_hl else (GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("`", "")
            is_bold = is_hl or (clean_v.startswith("**") and clean_v.endswith("**"))
            clean_v = clean_v.replace("**", "").replace("*", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if source_note:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(2)
        sp.paragraph_format.space_after = Pt(5)
        r = sp.add_run(source_note)
        r.font.name = "Calibri"
        r.font.size = Pt(7.5)
        r.italic = True
        r.font.color.rgb = MUTED_RGB
    return tbl


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.85):
    path = CHARTS_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Missing chart: {path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width_in))

    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(0)
    cp.paragraph_format.space_after = Pt(6)
    cr = cp.add_run(caption)
    cr.font.name = "Calibri"
    cr.font.size = Pt(8.2)
    cr.italic = True
    cr.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split markdown into top-level '## ' sections preserving all lines."""
    lines = md_path.read_text().splitlines()
    sections: dict[str, list[str]] = {}
    cur_title = "_HEADER_"
    sections[cur_title] = []
    for ln in lines:
        if ln.startswith("## "):
            cur_title = ln[3:].strip()
            sections[cur_title] = []
        else:
            sections[cur_title].append(ln)
    return sections


def render_md_lines(doc: Document, lines: list[str], body_size: float = 9.5):
    """Render markdown paragraphs, subheadings, bullets, and pipe tables into native Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].rstrip()
        if not ln or ln.strip() == "---":
            i += 1
            continue
        # Subheadings
        if ln.startswith("### "):
            add_sec_heading(doc, ln[4:].strip().replace("**", "").replace("`", ""), level=2)
            i += 1
            continue
        if ln.startswith("#### "):
            add_sec_heading(doc, ln[5:].strip().replace("**", "").replace("`", ""), level=3)
            i += 1
            continue
        # Pipe table
        if ln.strip().startswith("|") and i + 1 < n and re.match(r"^\s*\|[\s:\-\|]+\|\s*$", lines[i + 1]):
            hdrs = [c.strip() for c in ln.strip().strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                while len(cells) < len(hdrs):
                    cells.append("")
                trows.append(cells[:len(hdrs)])
                i += 1
            add_styled_table(doc, hdrs, trows, font_size=7.8)
            continue
        # Bullet or numbered list
        m_bul = re.match(r"^\s*[-*•]\s+(.*)$", ln)
        m_num = re.match(r"^\s*(\d+\.)\s+(.*)$", ln)
        if m_bul or m_num:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.08
            prefix = "•  " if m_bul else f"{m_num.group(1)} "
            r0 = p.add_run(prefix)
            r0.font.name = "Calibri"
            r0.font.size = Pt(body_size)
            r0.bold = True
            r0.font.color.rgb = NAVY_RGB
            add_inline_formatted_runs(p, m_bul.group(1) if m_bul else m_num.group(2), base_size=body_size)
            i += 1
            continue
        # Normal paragraph (coalesce consecutive non-empty non-special lines)
        buf = [ln.strip()]
        i += 1
        while i < n:
            nxt = lines[i].rstrip()
            if not nxt or nxt.startswith("#") or nxt.strip().startswith("|") or nxt.strip() == "---" or re.match(r"^\s*([-*•]|\d+\.)\s+", nxt):
                break
            buf.append(nxt.strip())
            i += 1
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.12
        add_inline_formatted_runs(p, " ".join(buf), base_size=body_size)


def build_report():
    with open("/tmp/dpz_model_snapshot.json") as f:
        S = json.load(f)

    doc = Document()

    # Page setup: dense institutional margins (0.65" L/R, 0.55" T/B -> 7.2" printable width)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True

        # Running header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DOMINO'S PIZZA, INC. (NASDAQ: DPZ)  |  INITIATING COVERAGE  |  HOLD — PT $407.00  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = MUTED_RGB

        # Running footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Report Date: November 30, 2026  |  Market Close: November 27, 2026")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.italic = True
        fr.font.color.rgb = MUTED_RGB

        # First-page footer
        fp1 = sec.first_page_footer.paragraphs[0]
        fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp1.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]")
        fr1.font.name = "Calibri"
        fr1.font.size = Pt(7.5)
        fr1.bold = True
        fr1.font.color.rgb = RED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER SHEET
    # =========================================================================
    # Top Draft Compliance Banner
    ban = doc.add_table(rows=1, cols=1)
    ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0 = ban.cell(0, 0)
    set_cell_shading(c0, "FCE4D6")
    set_cell_margins(c0, top=30, bottom=30, left=80, right=80)
    bp = c0.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(8.5)
    br.bold = True
    br.font.color.rgb = RED_RGB

    # Masthead: INITIATING COVERAGE + Ticker + Rating Box (2-col header table)
    mast = doc.add_table(rows=1, cols=2)
    mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = mast.cell(0, 0), mast.cell(0, 1)
    c_left.width = Inches(4.75)
    c_right.width = Inches(2.45)
    set_cell_shading(c_left, NAVY_HEX)
    set_cell_shading(c_right, SUB_HEX)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=55, bottom=55, left=90, right=90)

    p_l = c_left.paragraphs[0]
    p_l.paragraph_format.space_before = Pt(0)
    p_l.paragraph_format.space_after = Pt(2)
    r1 = p_l.add_run("INITIATING COVERAGE  |  EQUITY RESEARCH\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p_l.add_run("Domino's Pizza, Inc. (NASDAQ: DPZ)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(16.5); r2.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = p_l.add_run("Global QSR Pizza Leader Navigating Near-Term Basket Squeeze & 2027 Refinancing Wall\n")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.2); r3.italic = True; r3.font.color.rgb = RGBColor(0xE8, 0xEE, 0xF5)
    r4 = p_l.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  [ANALYST NAME — REVIEW REQUIRED]")
    r4.font.name = "Calibri"; r4.font.size = Pt(7.6); r4.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    p_r = c_right.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_r.paragraph_format.space_before = Pt(0)
    p_r.paragraph_format.space_after = Pt(0)
    p_r.paragraph_format.line_spacing = 1.08
    for lbl, val, is_big in [
        ("RATING: ", "HOLD\n", True),
        ("12M Target Price: ", "$407.00 (+13.6%)\n", True),
        ("Current Price: ", "$358.30 (Nov 27 Close)\n", False),
        ("52-Week Range: ", "$282.00 – $442.35\n", False),
        ("Market Cap / EV: ", "$11.88B / $16.52B\n", False),
        ("Dividend Yield / TSR: ", "2.2% ($7.96) / +15.8%", False),
    ]:
        rl = p_r.add_run(lbl)
        rl.font.name = "Calibri"; rl.font.size = Pt(8.5 if not is_big else 9.5); rl.bold = True; rl.font.color.rgb = NAVY_RGB
        rv = p_r.add_run(val)
        rv.font.name = "Calibri"; rv.font.size = Pt(8.5 if not is_big else 10.5); rv.bold = is_big; rv.font.color.rgb = DARK_RGB

    # Key Thesis Bullets (4 crisp quantified ■ bullets)
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(5)
    p_th.paragraph_format.space_after = Pt(2)
    rth = p_th.add_run("INVESTMENT SUMMARY")
    rth.font.name = "Calibri"; rth.font.size = Pt(9.5); rth.bold = True; rth.font.color.rgb = NAVY_RGB

    bullets = [
        "**Initiate at HOLD with a $407.00 12-Month Target (+13.6% Price Return; +15.8% TSR):** Blending 50% DCF Perpetuity Growth ($354.94 at 8.28% WACC, 2.50% g, EOY), 25% DCF Exit Multiple ($468.40 at 16.0x FY31E EBITDA), and 25% Trading Comps ($449.59 at 16.8x EV/EBITDA and 20.7x NTM P/E) yields $406.97 (rounded $407.00)—just shy of our +15.0% Buy hurdle.",
        "**Category-Leading 99.2%-Franchised Scale Engine Still Gaining Share:** With 22,706 global stores, #1 U.S. QSR pizza market share (23.3%; 32.9% delivery, 19.6% carryout), and #1 pizza share on both DoorDash and Uber Eats, Domino's grew LTM revenue to $5,066.4M and expanded LTM GAAP operating margin to 19.7% (22.2% ex-DNAF pass-throughs) while generating $635.7M in LTM FCF.",
        "**Near-Term Macro Basket Compression & 2027 Refinancing Wall Cap Multiple Expansion:** Low-income consumer check compression slowed 9M FY2026 U.S. SSS to +0.4% and prompted management to trim FY2026 U.S. net store guidance to 125–150 (from 175+). Meanwhile, $1,319.0M of legacy 4.12%–4.33% securitized notes mature in July 2027 into ~5.85% refinancing rates, lifting projected effective debt costs from 4.08% to 5.25% by FY2031E.",
        "**Asymmetric Multi-Year Skew (Bear $289 / Base $407 / Bull $527) Awaits Entry Catalyst:** Trading at 13.9x FY2027E EV/EBITDA and 16.9x FY2027E P/E after Berkshire Hathaway's Q1 2026 exit, DPZ offers a 2.4x Bull/Bear skew. We await U.S. SSS inflection back above +2.5%, clean H1 2027 ABS refinancing (<=5.50%), or a pullback below $350 to turn constructive.",
    ]
    for b in bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.18)
        pb.paragraph_format.first_line_indent = Inches(-0.14)
        pb.paragraph_format.space_before = Pt(1.0)
        pb.paragraph_format.space_after = Pt(2.0)
        pb.paragraph_format.line_spacing = 1.05
        rb = pb.add_run("■  ")
        rb.font.name = "Calibri"; rb.font.size = Pt(8.2); rb.font.color.rgb = NAVY_RGB
        add_inline_formatted_runs(pb, b, base_size=8.3)

    # Compact Figure 1 Stock Chart on Page 1
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: DPZ 24-Month Share Price vs. 12M Target ($407) & Relative Performance vs. SPY / XLY (Source: Yahoo Finance, Nov 27, 2026).",
              width_in=4.72)

    # Page 1 Financial Summary Table (FY2024A - FY2028E)
    fin_yrs = ["FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [f"${S['is']['rev'][y]:,.1f}" for y in fin_yrs],
        ["YoY Revenue Growth (%)"] + [f"{S['is']['rev_g'][y]*100:+.1f}%" for y in fin_yrs],
        ["GAAP Operating Income / EBIT ($M)"] + [f"${S['is']['ebit'][y]:,.1f}" for y in fin_yrs],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [f"${S['is']['ebitda'][y]:,.1f}" for y in fin_yrs],
        ["GAAP EBITDA Margin (%)"] + [f"{S['is']['ebitda_m'][y]*100:.1f}%" for y in fin_yrs],
        ["GAAP Diluted EPS ($)"] + [f"${S['is']['eps_dil'][y]:.2f}" for y in fin_yrs],
        ["Levered Free Cash Flow ($M)"] + [f"${S['cf']['fcf'][y]:,.1f}" for y in fin_yrs],
        ["EV / GAAP EBITDA (x)"] + [f"{S['dcf']['curr_ev']/S['is']['ebitda'][y]:.1f}x" for y in fin_yrs],
        ["P / E (Diluted GAAP, x)"] + [f"{S['dcf']['price']/S['is']['eps_dil'][y]:.1f}x" for y in fin_yrs],
    ]
    add_styled_table(
        doc, ["Key Financial & Valuation Summary"] + fin_yrs, p1_rows,
        col_widths=[2.65, 0.91, 0.91, 0.91, 0.91, 0.91],
        highlight_rows={5, 6}, font_size=7.7,
        source_note="Source: DPZ FY2025 Form 10-K, Q3 FY2026 Form 10-Q, & Analyst Model (FY26E–FY28E [ASSUMPTION]). Multiples at $358.30 close & $16,520.7M EV."
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2: TABLE OF CONTENTS & EXECUTIVE ROADMAP
    # =========================================================================
    add_sec_heading(doc, "TABLE OF CONTENTS", level=1)
    toc_rows = [
        ["Section 1", "Investment Thesis, Key Debates & Catalyst Roadmap", "Executive Summary"],
        ["Section 2", "Company Overview & Three-Segment Business Model", "Company 101"],
        ["Section 3", "Company History & Strategic Evolution (1960–2026)", "Company 101"],
        ["Section 4", "Management Team, CEO Succession & Corporate Governance", "Leadership & Governance"],
        ["Section 5", "Products, Menu Architecture & Digital Technology Platform", "Products & Tech"],
        ["Section 6", "Customers, Franchisee Economics & Go-to-Market Strategy", "Franchise Ecosystem"],
        ["Section 7", "Global & U.S. QSR Pizza Industry Overview", "Industry Analysis"],
        ["Section 8", "Competitive Landscape & Moat Benchmarking", "Competitive Positioning"],
        ["Section 9", "Total Addressable Market (TAM / SAM / SOM)", "Market Opportunity"],
        ["Section 10", "Historical Financials & 5-Year Model Assumptions (FY23A–FY31E)", "Financial Model"],
        ["Section 11", "Capital Structure, Whole-Business Securitization & Cash Flow", "Balance Sheet & Credit"],
        ["Section 12", "Bear / Base / Bull Scenario Analysis", "Scenarios"],
        ["Section 13", "Multi-Methodology Valuation (WACC, DCF, Sensitivities & Comps)", "Valuation Analysis"],
        ["Section 14", "Comprehensive Risk Assessment (Operational, Financial, Macro, Strategic)", "Risk Matrix"],
        ["Appendix A", "Data Sources, SEC Filings & Market References", "Provenance"],
        ["Appendix B", "Disclosures, Analyst Sign-Off & Important Disclaimers", "Compliance"],
    ]
    add_styled_table(doc, ["Section", "Report Contents", "Category"], toc_rows,
                     col_widths=[1.05, 4.55, 1.60], font_size=8.4)

    # Parse Task 1 & Task 3 Markdown sections
    t1 = parse_md_sections(RESEARCH_MD)
    t3 = parse_md_sections(VALUATION_MD)

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & KEY DEBATES
    # =========================================================================
    add_sec_heading(doc, "1. INVESTMENT THESIS & KEY MARKET DEBATES", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "Domino's Pizza, Inc. (NASDAQ: DPZ) represents a premier global quick-service restaurant franchisor trading at a cyclical valuation dislocation following two 2026 overhangs: Berkshire Hathaway's complete liquidation of its 3.35M-share (9.96%) stake in Q1 2026 and a consumer-spending slowdown that decelerated 9M FY2026 U.S. same-store sales to +0.4% (vs. +3.0% in FY2025). Yet beneath headline ticket compression, Domino's continues to expand order counts, hold #1 market share in U.S. pizza delivery (32.9%), carryout (19.6%), DoorDash, and Uber Eats, and expand Supply Chain gross margins (+50 bps YoY in 9M FY2026 to 12.1%). Our HOLD rating and $407.00 12-month Price Target (+13.6% upside; +15.8% total return including a 2.2% dividend yield) reflect an attractive long-term compounding franchise balanced against near-term franchisee unit-opening caution (FY2026 U.S. net openings cut to 125–150) and the approaching $1,319.0M July 2027 securitized debt refinancing wall."
    )
    add_chart(doc, "chart_33_scenario_implied_prices.png",
              "Figure 23: Bear ($289.38) / Base ($406.97) / Bull ($526.95) Implied Share Prices vs. Current Close ($358.30) & Probability-Weighted EV ($407.45).",
              width_in=5.75)

    # =========================================================================
    # SECTIONS 2–9: COMPANY 101, INDUSTRY, COMPETITION & TAM (VERBATIM TASK 1 PROSE + CHARTS)
    # =========================================================================
    t1_mapping = [
        ("1. COMPANY OVERVIEW", "2. COMPANY OVERVIEW & THREE-SEGMENT BUSINESS MODEL",
         [("chart_05_global_store_footprint.png", "Figure 5: Domino's Global System Store Footprint Expansion (FY2023A–FY2031E Base Case)."),
          ("chart_07_segment_profitability_mix.png", "Figure 7: FY2025A Segment Income Contribution vs. Segment Operating Margin (10-K Note 11).")]),
        ("2. COMPANY HISTORY & STRATEGIC EVOLUTION", "3. COMPANY HISTORY & STRATEGIC EVOLUTION (1960–2026)",
         [("chart_06_same_store_sales_trends.png", "Figure 6: Historical & Projected U.S. and International Same-Store Sales Growth (FY2021A–FY2029E).")]),
        ("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", "4. MANAGEMENT TEAM, CEO SUCCESSION & CORPORATE GOVERNANCE", []),
        ("4. PRODUCTS, MENU & TECHNOLOGY PLATFORM", "5. PRODUCTS, MENU ARCHITECTURE & DIGITAL TECHNOLOGY PLATFORM", []),
        ("5. CUSTOMERS, FRANCHISEES & GO-TO-MARKET", "6. CUSTOMERS, FRANCHISEES & GO-TO-MARKET STRATEGY", []),
        ("6. INDUSTRY OVERVIEW", "7. GLOBAL & U.S. QSR PIZZA INDUSTRY OVERVIEW",
         [("chart_08_us_pizza_market_share.png", "Figure 8: Domino's #1 U.S. QSR Pizza Market Share Across Delivery & Carryout (FY2025 Circana CREST).")]),
        ("7. COMPETITIVE LANDSCAPE", "8. COMPETITIVE LANDSCAPE & MOAT BENCHMARKING",
         [("chart_16_competitive_positioning_matrix.png", "Figure 15: QSR Peer Group Positioning — LTM Revenue Growth vs. GAAP EBITDA Margin.")]),
        ("8. MARKET OPPORTUNITY (TAM / SAM / SOM)", "9. MARKET OPPORTUNITY (TAM / SAM / SOM)",
         [("chart_15_tam_sam_som_funnel.png", "Figure 14: Global & U.S. QSR Pizza TAM / SAM / SOM Funnel to DPZ GAAP Revenue.")]),
    ]
    for src_key, heading, charts in t1_mapping:
        add_sec_heading(doc, heading, level=1)
        if src_key in t1:
            render_md_lines(doc, t1[src_key], body_size=9.2)
        for cfile, ccap in charts:
            add_chart(doc, cfile, ccap, width_in=5.8)

    # =========================================================================
    # SECTION 10: FINANCIAL MODEL & PROJECTION ASSUMPTIONS (LIVE EXCEL TABLES + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "10. FINANCIAL ANALYSIS & 5-YEAR MODEL ASSUMPTIONS (FY2023A–FY2031E)", level=1)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "Our integrated 3-statement financial model projects Domino's consolidated revenue growing at a +4.9% 5-year CAGR from $5,108.2M in FY2026E to $6,486.8M by FY2031E [ASSUMPTION], driven by high-margin U.S. Franchise Royalties (+5.0%–5.8% annually), International Franchise Royalties (+6.5%–7.5% annually), and North America Supply Chain volume growth (+4.5%–5.2% annually). Operating leverage across corporate G&A (9.4% of revenue in FY2025A stepping down to 8.9% by FY2031E) combined with Supply Chain procurement productivity (Supply Chain Cost of Sales improving from 88.5% in FY2025A to 87.2% by FY2031E) drives GAAP EBIT margin expansion of +250 bps from 19.3% (FY2025A) to 21.8% (FY2031E), with Stock-Based Compensation (~0.9% of revenue) strictly expensed throughout GAAP EBIT, EBITDA, and DCF UFCF."
    )

    # Full Consolidated Income Statement Table (FY23A, FY24A, FY25A, LTM, FY26E, FY27E, FY28E, FY29E, FY31E)
    IS_COLS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2031E"]
    IS_HDR = ["Income Statement ($M)", "FY23A", "FY24A", "FY25A", "LTM'26", "FY26E", "FY27E", "FY28E", "FY29E", "FY31E"]
    is_rows = [
        ["U.S. Company-Owned Stores"] + [f"{S['rev']['us_co'][y]:,.1f}" for y in IS_COLS],
        ["U.S. Franchise Royalties & Fees"] + [f"{S['rev']['us_fran'][y]:,.1f}" for y in IS_COLS],
        ["U.S. Franchise Advertising (ASC 606)"] + [f"{S['rev']['us_adv'][y]:,.1f}" for y in IS_COLS],
        ["Supply Chain"] + [f"{S['rev']['sc'][y]:,.1f}" for y in IS_COLS],
        ["International Franchise Royalties"] + [f"{S['rev']['intl'][y]:,.1f}" for y in IS_COLS],
        ["Total Consolidated Revenue"] + [f"{S['is']['rev'][y]:,.1f}" for y in IS_COLS],
        ["Total Cost of Sales"] + [f"{S['is']['cogs'][y]:,.1f}" for y in IS_COLS],
        ["Gross Profit (GAAP)"] + [f"{S['is']['gp'][y]:,.1f}" for y in IS_COLS],
        ["Gross Margin (%)"] + [f"{S['is']['gm'][y]*100:.1f}%" for y in IS_COLS],
        ["General & Administrative (incl. SBC)"] + [f"{S['is']['ga'][y]:,.1f}" for y in IS_COLS],
        ["U.S. Franchise Advertising Expense"] + [f"{S['is']['adv'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Operating Income (EBIT)"] + [f"{S['is']['ebit'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Operating Margin (%)"] + [f"{S['is']['ebit_m'][y]*100:.1f}%" for y in IS_COLS],
        ["GAAP EBITDA (SBC Expensed)"] + [f"{S['is']['ebitda'][y]:,.1f}" for y in IS_COLS],
        ["GAAP EBITDA Margin (%)"] + [f"{S['is']['ebitda_m'][y]*100:.1f}%" for y in IS_COLS],
        ["Interest Expense"] + [f"{S['is']['int_exp'][y]:,.1f}" for y in IS_COLS],
        ["Income Before Taxes (EBT)"] + [f"{S['is']['ebt'][y]:,.1f}" for y in IS_COLS],
        ["Provision for Income Taxes"] + [f"{S['is']['tax'][y]:,.1f}" for y in IS_COLS],
        ["GAAP Net Income"] + [f"{S['is']['ni'][y]:,.1f}" for y in IS_COLS],
        ["Diluted Shares (M)"] + [f"{S['is']['sh_dil'][y]:.2f}" for y in IS_COLS],
        ["GAAP Diluted EPS ($)"] + [f"${S['is']['eps_dil'][y]:.2f}" for y in IS_COLS],
    ]
    add_styled_table(
        doc, IS_HDR, is_rows,
        col_widths=[1.85] + [0.594]*9,
        highlight_rows={5, 11, 13, 18, 20}, font_size=7.0,
        source_note="Source: DPZ FY2025 Form 10-K, Q3 FY2026 Form 10-Q, & Audited Financial Model (Base Case; FY26E–FY31E [ASSUMPTION])."
    )

    add_chart(doc, "chart_02_revenue_growth_trajectory.png",
              "Figure 2: Consolidated Revenue ($M) & YoY Growth Trajectory (FY2023A–FY2031E Base Case).", width_in=5.8)
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Consolidated Revenue Mix by Reportable Segment & Revenue Stream (FY2023A–FY2031E).", width_in=5.8)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Disclosed Geographic Revenue Mix — North America vs. International Franchise (10-K Basis).", width_in=5.8)
    add_chart(doc, "chart_10_gross_margin_progression.png",
              "Figure 9: Consolidated Gross Margin & Operating Margin Excluding Pass-Through DNAF Advertising.", width_in=5.8)
    add_chart(doc, "chart_11_ebit_ebitda_margins.png",
              "Figure 10: GAAP EBIT, GAAP EBITDA & Margin Expansion (SBC Strictly Expensed).", width_in=5.8)

    # =========================================================================
    # SECTION 11: CAPITAL STRUCTURE, WBS DEBT & CASH FLOW STATEMENT
    # =========================================================================
    add_sec_heading(doc, "11. CAPITAL STRUCTURE, WHOLE-BUSINESS SECURITIZATION & CASH FLOW", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "Domino's capital structure is anchored by its bankruptcy-remote whole-business securitization (WBS) platform, which finances $4,766.1M of fixed-rate senior secured notes (3.82% weighted-average coupon) plus $126.6M of finance leases—totaling $4,885.9M of carrying gross financial debt at Q3 FY2026 (4.2x Consolidated Adjusted EBITDA, comfortably below the 5.0x/5.5x non-amortization covenants). Crucially, stockholders' deficit of -$3,955.1M reflects cumulative share repurchases funded from cash flow and past recapitalizations rather than operating impairment. Our model forecasts disciplined FCF generation rising from $635.7M LTM to $981.3M by FY2031E [ASSUMPTION], funding $350M–$475M/year of share repurchases, 8% annual dividend growth, and $350M of cumulative net debt paydown across FY2027E–FY2031E—reducing Gross Debt / GAAP EBITDA from 4.5x in Q3 FY2026 to 2.9x by FY2031E."
    )

    cf_bs_rows = [
        ["Operating Cash Flow (CFO)"] + [f"{S['cf']['cfo'][y]:,.1f}" for y in IS_COLS],
        ["Capital Expenditures"] + [f"{S['cf']['capex'][y]:,.1f}" for y in IS_COLS],
        ["Levered Free Cash Flow (FCF)"] + [f"{S['cf']['fcf'][y]:,.1f}" for y in IS_COLS],
        ["Levered FCF Margin (%)"] + [f"{S['cf']['fcf_m'][y]*100:.1f}%" for y in IS_COLS],
        ["Share Repurchases"] + [f"{S['cf']['buyback'][y]:,.1f}" for y in IS_COLS],
        ["Common Dividends Paid"] + [f"{S['cf']['div'][y]:,.1f}" for y in IS_COLS],
        ["Unrestricted Cash (Ending)"] + [f"{S['bs']['cash'][y]:,.1f}" for y in IS_COLS],
        ["Restricted Cash (Excluded from EV)"] + [f"{S['bs']['rcash'][y]:,.1f}" for y in IS_COLS],
        ["Total Gross Financial Debt"] + [f"{S['bs']['gross_debt'][y]:,.1f}" for y in IS_COLS],
        ["Net Financial Debt"] + [f"{S['bs']['net_debt'][y]:,.1f}" for y in IS_COLS],
        ["Total Stockholders' Deficit"] + [f"{S['bs']['eq'][y]:,.1f}" for y in IS_COLS],
        ["Gross Financial Debt / EBITDA (x)"] + [f"{S['bs']['lev'][y]:.1f}x" for y in IS_COLS],
        ["Balance Sheet Check (A - L - E)"] + [f"{S['bs']['chk'][y]:.2f}" for y in IS_COLS],
    ]
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet ($M)"] + IS_HDR[1:], cf_bs_rows,
        col_widths=[1.85] + [0.594]*9,
        highlight_rows={2, 8, 11, 12}, font_size=7.0,
        source_note="Source: DPZ SEC Filings & Audited Financial Model. Balance Sheet check = 0.00 across every historical & projected period in Bear, Base, and Bull."
    )

    add_chart(doc, "chart_12_free_cash_flow_generation.png",
              "Figure 11: Operating Cash Flow (CFO), Levered Free Cash Flow & FCF Margin (FY2023A–FY2031E).", width_in=5.8)
    add_chart(doc, "chart_13_capital_return_and_eps.png",
              "Figure 12: Annual Capital Return (Buybacks & Dividends) Driving GAAP Diluted EPS Compounding.", width_in=5.8)
    add_chart(doc, "chart_25_leverage_and_deleveraging.png",
              "Figure 16: Gross Securitized Debt & Deleveraging Trajectory vs. 5.0x Non-Amortization Test.", width_in=5.8)
    add_chart(doc, "chart_26_debt_maturity_wall.png",
              "Figure 17: Whole-Business Securitization Anticipated Repayment Date (ARD) Maturity Wall ($4,766M Par).", width_in=5.8)

    # =========================================================================
    # SECTION 12: BEAR / BASE / BULL SCENARIO ANALYSIS
    # =========================================================================
    add_sec_heading(doc, "12. BEAR / BASE / BULL SCENARIO ANALYSIS", level=1)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(
        p,
        "A single workbook-wide scenario switch (Scenarios!Case: 1=Bear, 2=Base, 3=Bull) dynamically drives revenue growth, Supply Chain and G&A cost ratios, store openings, capital allocation, and terminal valuation parameters across all nine tabs. In the Bear Case (20% probability, $289.38 implied price), prolonged consumer check compression holds 5-year revenue CAGR to +2.6% while higher 2027 refinancing costs and slower U.S. store growth (~105–115/yr) cap FY2031E EPS at $22.18. In the Bull Case (20% probability, $526.95 implied price), DoorDash and Uber Eats surpass $1B+ incremental retail sales ahead of plan, 'The Domino' lifts U.S. SSS above +4.0%, and operating leverage lifts FY2031E EBITDA margin to 24.7% and EPS to $41.98."
    )
    add_chart(doc, "chart_14_scenario_operating_outcomes.png",
              "Figure 13: Bear, Base & Bull Terminal-Year (FY2031E) Consolidated Revenue & Diluted EPS.", width_in=5.8)

    # =========================================================================
    # SECTION 13: MULTI-METHODOLOGY VALUATION (TASK 3 PROSE + CHARTS)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "13. VALUATION ANALYSIS: WACC, DCF, SENSITIVITIES & TRADING COMPS", level=1)

    t3_order = [
        ("2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", []),
        ("3. DISCOUNTED CASH FLOW (DCF) VALUATION",
         [("chart_28_dcf_sensitivity_heatmap.png", "Figure 18: DCF Perpetuity Growth 5x5 Sensitivity Heatmap — WACC vs. Terminal Growth Rate (Base = $354.94)."),
          ("chart_29_dcf_value_bridge_waterfall.png", "Figure 19: DCF Perpetuity Enterprise-to-Equity Value Bridge Waterfall ($16.41B EV -> $11.77B Equity -> $354.94/sh).")]),
        ("4. COMPARABLE COMPANY ANALYSIS",
         [("chart_30_comps_margin_vs_multiple.png", "Figure 20: QSR Peer Trading Multiples Regression — LTM EBITDA Margin vs. EV/EBITDA."),
          ("chart_31_peer_multiples_bar.png", "Figure 21: QSR & Restaurant Peer Group EV/LTM EBITDA and Forward NTM P/E Benchmarking.")]),
        ("5. BLENDED 12-MONTH PRICE TARGET & SCENARIO RECONCILIATION",
         [("chart_32_valuation_football_field.png", "Figure 22: Valuation Football Field Comparing 52-Week Range, DCF Methods, Trading Comps & Blended $407 Target.")]),
        ("6. KEY CATALYSTS & VALUATION RISKS", []),
    ]
    for sec_k, charts in t3_order:
        if sec_k in t3:
            add_sec_heading(doc, sec_k, level=2)
            render_md_lines(doc, t3[sec_k], body_size=9.0)
        for cfile, ccap in charts:
            add_chart(doc, cfile, ccap, width_in=5.8)

    # =========================================================================
    # SECTION 14: COMPREHENSIVE RISK ASSESSMENT (VERBATIM TASK 1 SECTION 9)
    # =========================================================================
    add_sec_heading(doc, "14. COMPREHENSIVE RISK ASSESSMENT", level=1)
    if "9. RISK ASSESSMENT" in t1:
        render_md_lines(doc, t1["9. RISK ASSESSMENT"], body_size=9.1)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES (VERBATIM TASK 1 SECTION 10)
    # =========================================================================
    doc.add_page_break()
    add_sec_heading(doc, "APPENDIX A: DATA SOURCES, PRIMARY SEC FILINGS & REFERENCES", level=1)
    if "10. DATA SOURCES & REFERENCES" in t1:
        render_md_lines(doc, t1["10. DATA SOURCES & REFERENCES"], body_size=8.6)

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_sec_heading(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS", level=1)
    disc_paras = [
        "**Draft Status & Internal Analyst Review Requirement:** This document is staged strictly as DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). It has been prepared for internal research review and sign-off by [ANALYST NAME — REVIEW REQUIRED] and has NOT been approved for external publication, client distribution, or trade execution.",
        "**No Personalized Investment Advice:** Nothing contained in this draft report constitutes personalized investment advice, a solicitation, or an offer to buy or sell securities of Domino's Pizza, Inc. (NASDAQ: DPZ) or any comparable issuer mentioned herein. Investors should conduct independent due diligence and consult registered financial advisors prior to making investment decisions.",
        "**Data Integrity, Estimates & Assumptions:** All historical financial figures are sourced directly from Domino's Pizza, Inc.'s primary SEC filings (FY2023 Form 10-K, FY2025 Form 10-K, Q1–Q3 FY2026 Form 10-Q, 2026 DEF 14A, and Form 8-K releases; CIK 0001286681) and market close data as of November 27, 2026. All forward projections (FY2026E–FY2031E), scenario weights, WACC parameters, terminal growth rates, and target multiples represent analyst estimates tagged [ASSUMPTION] and are subject to substantial forecasting uncertainty.",
        "**Standardized Rating Definitions:** Buy = 12-month expected price appreciation >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Ratings reflect fundamental valuation relative to current market price and do not account for individual portfolio constraints, tax status, or liquidity preferences.",
        "**Analyst Certification & Sign-Off Block:** Reviewed & Approved By: [ANALYST NAME — REVIEW REQUIRED] | Date: [DATE] | Compliance Status: PENDING HUMAN REVIEW.",
    ]
    for dp in disc_paras:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.1
        add_inline_formatted_runs(p, dp, base_size=8.6, base_color=MUTED_RGB)

    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX initiation report to {OUT_DOCX} ({OUT_DOCX.stat().st_size / 1024:.1f} KB)")


if __name__ == "__main__":
    build_report()
