#!/usr/bin/env python3
"""
BAE Systems plc (LSE: BA.L | BAES.L) — Task 5 Institutional DOCX Report Assembly
Programmatically builds BAES.L_Initiation_Report_2026-11-30.docx from:
  - LibreOffice-recalculated Excel model (data_only=True)
  - Task 1 Research Document prose (stripped cleanly of raw markdown tokens)
  - Task 3 Valuation Analysis & Scenario Audit
  - Task 4 20 x 300 DPI PNG charts (embedded at <= 6.0" width)
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/BAES.L")
MODEL_PATH = ROOT / "models" / "BAES.L_Financial_Model_2026-11-30.xlsx"
TASK1_PATH = ROOT / "reports" / "BAES.L_Research_Document_2026-11-30.md"
CHARTS_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "BAES.L_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
LIGHT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LIGHT_GREY_HEX = "F2F2F2"
RED_HEX = "C00000"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
SLATE_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0xC0, 0x00, 0x00)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=75, right=75) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def add_inline_formatted_runs(p, text: str, base_size: float = 9.5, base_color: RGBColor = DARK_RGB) -> None:
    """Convert inline markdown (**bold**, *italic*, `code`, [label](url)) cleanly into Word runs with ZERO raw markdown tokens."""
    # Replace markdown links [label](url) -> label (url) or label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^\)]+)\)", r"\1 (\2)", text)
    # Remove backticks
    text = text.replace("`", "")
    # Split on **bold** segments first
    tokens = re.split(r"(\*\*[^*]+\*\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            run = p.add_run(tok[2:-2])
            run.bold = True
            run.font.name = "Calibri"
            run.font.size = Pt(base_size)
            run.font.color.rgb = base_color
        else:
            # Handle *italic* within non-bold
            subtoks = re.split(r"(\*[^*]+\*)", tok)
            for st in subtoks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    run = p.add_run(st[1:-1])
                    run.italic = True
                else:
                    run = p.add_run(st.replace("*", ""))
                run.font.name = "Calibri"
                run.font.size = Pt(base_size)
                run.font.color.rgb = base_color


def add_heading_bar(doc: Document, title: str) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    shade_cell(cell, NAVY_HEX)
    set_cell_margins(cell, top=55, bottom=55, left=100, right=100)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(11.5)
    r.font.color.rgb = WHITE_RGB
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)


def add_subhead(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.color.rgb = NAVY_RGB


def add_body_para(doc: Document, text: str, space_after: float = 4.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(p, text, base_size=9.5)


def add_bullet_para(doc: Document, text: str, bullet_char: str = "• ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rb = p.add_run(bullet_char)
    rb.bold = True
    rb.font.name = "Calibri"
    rb.font.size = Pt(9.5)
    rb.font.color.rgb = NAVY_RGB
    add_inline_formatted_runs(p, text, base_size=9.5)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    *,
    bold_rows: set[int] | None = None,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.0,
    caption: str | None = None,
    source: str | None = None,
) -> None:
    bold_rows = bold_rows or set()
    highlight_rows = highlight_rows or set()
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.bold = True
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.color.rgb = NAVY_RGB

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=40, bottom=40, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[1 + i]
        is_b = i in bold_rows
        is_hi = i in highlight_rows
        fill = MED_BLUE_HEX if is_hi else (LIGHT_GREY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, fill)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.bold = is_b or is_hi
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.color.rgb = DARK_RGB

    if source:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(2)
        ps.paragraph_format.space_after = Pt(5)
        rs = ps.add_run(f"Source: {source}")
        rs.italic = True
        rs.font.name = "Calibri"
        rs.font.size = Pt(7.5)
        rs.font.color.rgb = SLATE_RGB


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.85) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(CHARTS_DIR / filename), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.italic = True
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.0)
    rc.font.color.rgb = SLATE_RGB


def parse_task1_sections(md_text: str) -> dict[str, str]:
    """Split Task 1 markdown into numbered sections cleanly."""
    parts = re.split(r"\n## (\d+\. [^\n]+)\n", md_text)
    sections = {}
    for i in range(1, len(parts), 2):
        hdr = parts[i].strip()
        body = parts[i + 1].strip()
        sec_num = hdr.split(".")[0]
        sections[sec_num] = body
    return sections


def render_markdown_block(doc: Document, md_body: str) -> None:
    """Render clean prose, subheadings, bullets, and markdown tables into Word with ZERO raw markdown tokens."""
    lines = md_body.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("### "):
            add_subhead(doc, line[4:].replace("**", "").strip())
            i += 1
        elif line.startswith("#### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(5)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(line[5:].replace("**", "").strip())
            r.bold = True
            r.font.name = "Calibri"
            r.font.size = Pt(9.8)
            r.font.color.rgb = NAVY_RGB
            i += 1
        elif line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            # Markdown table block
            t_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip().replace("**", "") for c in t_lines[0].strip("|").split("|")]
            rows = []
            bold_r = set()
            for r_idx, tl in enumerate(t_lines[2:]):
                cols = [c.strip() for c in tl.strip("|").split("|")]
                if any("**Total" in c or "**BAE Systems" in c for c in cols):
                    bold_r.add(r_idx)
                rows.append(cols)
            add_styled_table(doc, headers, rows, bold_rows=bold_r, font_size=7.8)
        elif line.startswith("* ") or line.startswith("- "):
            add_bullet_para(doc, line[2:].strip())
            i += 1
        elif re.match(r"^\d+\.\s+", line):
            add_bullet_para(doc, re.sub(r"^\d+\.\s+", "", line), bullet_char="▪ ")
            i += 1
        else:
            add_body_para(doc, line)
            i += 1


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

    with open(ROOT / "data" / "model_summary.json") as f:
        msum = json.load(f)

    task1_secs = parse_task1_sections(TASK1_PATH.read_text())

    doc = Document()
    # Page Setup: Letter / 0.65" margins for dense institutional equity research layout
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header on pages 2+
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("BAE Systems plc (LSE: BA.L | BAES.L) — Initiating Coverage | 2026-11-30 | DRAFT — FOR INTERNAL REVIEW ONLY")
        rh.font.name = "Calibri"; rh.font.size = Pt(7.5); rh.font.color.rgb = SLATE_RGB
        # Running footer
        ftr = sec.footer.paragraphs[0]
        ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rf = ftr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared for [ANALYST NAME — REVIEW REQUIRED]")
        rf.font.name = "Calibri"; rf.font.size = Pt(7.5); rf.font.color.rgb = SLATE_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET
    # =========================================================================
    # Draft Banner
    p_dr = doc.add_paragraph()
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0)
    p_dr.paragraph_format.space_after = Pt(3)
    rdr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rdr.bold = True; rdr.font.name = "Calibri"; rdr.font.size = Pt(8.5); rdr.font.color.rgb = RED_RGB

    # Masthead Table
    mh = doc.add_table(rows=1, cols=2)
    mh.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = mh.cell(0, 0), mh.cell(0, 1)
    shade_cell(c0, NAVY_HEX); shade_cell(c1, NAVY_HEX)
    set_cell_margins(c0, top=70, bottom=70, left=100, right=60)
    set_cell_margins(c1, top=70, bottom=70, left=60, right=100)
    p0 = c0.paragraphs[0]; p0.paragraph_format.space_after = Pt(1)
    r0a = p0.add_run("INITIATING COVERAGE\n"); r0a.bold = True; r0a.font.size = Pt(9); r0a.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE); r0a.font.name = "Calibri"
    r0b = p0.add_run("BAE Systems plc (LSE: BA.L | BAES.L)"); r0b.bold = True; r0b.font.size = Pt(15); r0b.font.color.rgb = WHITE_RGB; r0b.font.name = "Calibri"
    p0s = c0.add_paragraph(); p0s.paragraph_format.space_after = Pt(0)
    r0s = p0s.add_run("European & Global Aerospace & Defense | UK-Adopted IFRS (GBP)"); r0s.font.size = Pt(8.5); r0s.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2); r0s.font.name = "Calibri"

    p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT; p1.paragraph_format.space_after = Pt(0)
    r1a = p1.add_run("RATING: HOLD\n"); r1a.bold = True; r1a.font.size = Pt(13); r1a.font.color.rgb = RGBColor(0xFF, 0xD9, 0x66); r1a.font.name = "Calibri"
    r1b = p1.add_run("12M Target: £21.70 (2,170p) | +12.5% Upside\n"); r1b.bold = True; r1b.font.size = Pt(9.5); r1b.font.color.rgb = WHITE_RGB; r1b.font.name = "Calibri"
    r1c = p1.add_run("Close (2026-11-27): £19.29 (1,929p) | Report: 2026-11-30"); r1c.font.size = Pt(8); r1c.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2); r1c.font.name = "Calibri"

    # Analyst Metadata & Market Snapshot Strip
    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(2); p_meta.paragraph_format.space_after = Pt(2)
    rm = p_meta.add_run("Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]  |  Market Cap: £57.0B ($74.5B)  |  EV: £60.4B  |  Net Debt (H1 26 ex-Leases): £3.19B  |  52W Range: £15.29–£23.60 (1,529p–2,360p)  |  FY26E Yield: 2.1%  |  Backlog: £84.0B")
    rm.font.name = "Calibri"; rm.font.size = Pt(7.6); rm.font.color.rgb = SLATE_RGB; rm.bold = True

    # Headline Hook
    p_hk = doc.add_paragraph()
    p_hk.paragraph_format.space_before = Pt(1); p_hk.paragraph_format.space_after = Pt(3)
    rhk = p_hk.add_run("Record £84bn Backlog & Upgraded £3bn FCF Anchored Against Elevated 5.1% UK Gilt Yields; Initiate at HOLD (£21.70 / 2,170p)")
    rhk.bold = True; rhk.font.name = "Calibri"; rhk.font.size = Pt(10.5); rhk.font.color.rgb = NAVY_RGB

    # 4 Concise Quantified Executive Bullets (■)
    exec_bullets = [
        "**Initiate at HOLD — £21.70 (2,170p) 12M Target (+12.5% Upside; +14.6% Total Return):** Record £84.0bn backlog (H1 26), £33bn YTD orders, twice-upgraded FY26E FCF of c.£3.0bn (12 Nov 2026), and Moody's A3 (Stable) rating are largely priced in at £19.29 (1,929p; 19.2x FY27E P/E) against elevated 5.10% UK 10Y Gilt yields (8.23% WACC).",
        "**Unmatched Transatlantic & Multi-Domain Moat:** 43% U.S. sales (F-35 EW, Space & Mission Systems [ex-Ball], THAAD/APKWS, AMPV), 27% UK (Dreadnought, SSN-AUKUS, Type 26, GCAP), and 12% Europe (Hägglunds CV90, Bofors, 37.5% MBDA) capture NATO 2%->3%+ GDP rearmament and $950bn+ U.S. defense spend simultaneously.",
        "**Compounding Margins & Net Cash Trajectory:** Base Case models +7.7% Group Sales CAGR (£30.7B FY25A -> £44.5B FY30E), +230 bps Underlying RoS expansion (10.8% -> 13.2%) as Electronic Systems (15.5% H1 26 RoS) scales and Maritime recovers, +14.9% Underlying EPS CAGR (75.2p -> 150.9p), and Net Cash by FY29E.",
        "**Balanced Risk/Reward & Upgrade Trigger:** Blended target (50% DCF £21.80 + 25% NTM EV/EBITDA £23.99 + 25% NTM P/E £19.24; 0% M&A weight due to UK Golden Share) aligns with £21.48 probability-weighted value (Bear £14.80 / Base £21.70 / Bull £27.50). Pullback <£18.80 (1,880p) or UK Gilt <4.60% triggers BUY."
    ]
    for b in exec_bullets:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Inches(0.18)
        p.paragraph_format.first_line_indent = Inches(-0.12)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.line_spacing = 1.06
        rb = p.add_run("■ "); rb.bold = True; rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.color.rgb = NAVY_RGB
        add_inline_formatted_runs(p, b, base_size=8.6)

    # Page 1 Figure 1 (compact height so Table 1 fits 100% on Page 1!)
    add_chart(doc, "chart_01_stock_price_vs_ftse100.png", "Figure 1: BAE Systems plc (LSE: BA.L) 5-Year Share Price vs. FTSE 100 Rebased (GBp, to 2026-11-27 Close).", width_in=4.85)

    # Compact Financial Summary Table on Page 1 (9 crisp rows -> fits cleanly on Page 1!)
    def fmt_m(v): return f"{v:,.0f}"
    def fmt_p(v): return f"{v:.1f}%"
    p1_cols = [3, 4, 5, 6, 7, 8]  # FY23A..FY28E
    p1_hdrs = ["Key Metric (£m / p)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Group Sales (APM, incl. JVs)"] + [fmt_m(ws_rev.cell(13, c).value) for c in p1_cols],
        ["Statutory IFRS Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["Underlying EBIT (APM) / RoS %"] + [f"{fmt_m(ws_is.cell(40, c).value)} ({ws_is.cell(41, c).value*100:.1f}%)" for c in p1_cols],
        ["Statutory Operating Profit (EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["Statutory EBITDA"] + [fmt_m(ws_is.cell(37, c).value) for c in p1_cols],
        ["Underlying Basic EPS (pence)"] + [f"{ws_is.cell(43, c).value:.1f}p" for c in p1_cols],
        ["Statutory Diluted EPS (pence / £)"] + [f"{ws_is.cell(32, c).value:.1f}p (£{ws_is.cell(31, c).value:.2f})" for c in p1_cols],
        ["Dividend per Share (pence)"] + [f"{ws_is.cell(33, c).value:.1f}p" for c in p1_cols],
        ["Group Free Cash Flow (APM) | Net Debt"] + [f"{fmt_m(ws_cf.cell(31, c).value)} | {fmt_m(ws_bs.cell(43, c).value)}" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, bold_rows={0, 2, 5, 8}, highlight_rows={5}, font_size=7.2,
                     caption="Table 1: BAE Systems plc — Summary Historical & Projected Financials (Base Case, GBP £m)",
                     source="BAE Systems Annual Reports (FY23–FY25) & Audited Financial Model [ASSUMPTION FY26E–FY28E]")

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS, PILLARS & CATALYSTS
    # =========================================================================
    add_heading_bar(doc, "1. INVESTMENT THESIS, CORE PILLARS & UPCOMING CATALYSTS")
    add_body_para(doc, "BAE Systems plc stands at the intersection of the strongest Western defense rearmament cycle in four decades and a decade-long internal transformation that eliminated its historic UK defined-benefit pension overhang, diversified its earnings into high-margin U.S. defense electronics and space payloads via the $5.55bn Ball Aerospace acquisition, and expanded its contracted order backlog to an all-time record of £84.0bn as of 30 June 2026 (with £33bn of additional order intake secured year-to-date through 12 November 2026).")
    add_body_para(doc, "Our HOLD rating and £21.70 (2,170p) 12-month Price Target (+12.5% capital upside; +14.6% total return) reflect valuation discipline rather than fundamental hesitation. Following a multi-year re-rating driven by NATO rearmament, BA.L trades at 19.2x FY27E Underlying P/E (matching the 19.2x global defense prime median) while UK 10-Year Gilt yields sit near multi-year highs at 5.10% (producing an 8.23% GBP WACC). Every 50 bps decline in UK gilt yields adds +220p (+11.4%) to our DCF value, positioning BAE Systems as a premier core holding and top pullback buy candidate below 1,880p (£18.80).")

    add_subhead(doc, "Four Structural Pillars Underpinning Long-Term Compounding")
    for p_txt in [
        "**1. Unmatched Multi-Decade Backlog Visibility (£84.0bn / 2.7x Sales):** Secured sovereign orders across UK Dreadnought (£10.2bn+ in 2026 funding), Type 26 frigates (UK, Australia, Canada, and Norway's £10bn selection), Türkiye Typhoon (£4.6bn), GCAP Edgewing (£5bn+ initial awards), and SSN-AUKUS provide multi-decade baseline utilization.",
        "**2. Margin-Accretive Mix Shift & Maritime Inflection:** High-margin Electronic Systems (15.5% H1 26 RoS) and Platforms & Services (11.9% H1 26 RoS; Hägglunds/Bofors +32% in FY25) expand Group margins while Maritime's temporary margin trough (6.1% H1 26 on first-in-class Type 26 hulls) normalizes toward 8.5%–9.0% over FY27E–FY30E.",
        "**3. Hidden Sovereign Missile Value in 37.5% MBDA Stake:** MBDA doubled missile production from 2023 to 2025 (€5.8bn FY25 revenue, +17% YoY) and targets a further +40% ramp in 2026. While properly modeled inside IFRS Operating Profit and UFCF (avoiding EV double-counting), BAE's 37.5% stake carries an estimated standalone SOTP value of £3.4bn–£4.4bn (115p–150p/sh) versus £614m IFRS book value.",
        "**4. Fortress A3 Balance Sheet & 22-Year Dividend Growth Streak:** Post-Ball deleveraging cut Net Debt (ex-leases) to £3,173m (~0.8x EBITDA) at H1 2026, earning Moody's upgrade to A3 (Stable) in February 2026 while supporting c.£1.6bn in FY26 shareholder returns (progressive dividend + £500m buyback) and a swing to Net Cash by FY29E."
    ]:
        add_bullet_para(doc, p_txt)

    add_chart(doc, "chart_06_order_backlog_and_intake.png", "Figure 2: BAE Systems Record Order Backlog (£bn), Annual Order Intake & Book-to-Bill Ratio (FY2022A–FY2030E).")
    add_chart(doc, "chart_13_pension_surplus_transformation.png", "Figure 3: Structural Balance-Sheet De-Risking — Net IAS 19 Pension Deficit-to-Surplus Swing (FY2021A–FY2025A).")

    # =========================================================================
    # SECTIONS 2–9: COMPANY 101, INDUSTRY & COMPETITIVE ANALYSIS (TASK 1 PROSE)
    # =========================================================================
    sec_map = [
        ("1", "2. COMPANY OVERVIEW & GLOBAL FOOTPRINT", [("chart_02_sales_vs_ifrs_revenue.png", "Figure 4: Group Sales (APM, incl. JVs) vs. Statutory IFRS Revenue & YoY Growth (FY2022A–FY2030E)."),
                                                         ("chart_03_revenue_by_product_stacked_area.png", "Figure 5: Core Priority — Group Sales Breakdown Across Five Operating Sectors (FY2022A–FY2030E)."),
                                                         ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 6: Core Priority — Group Sales by Destination Geography (FY2022A–FY2030E).")]),
        ("2", "3. COMPANY HISTORY & STRATEGIC EVOLUTION", []),
        ("3", "4. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []),
        ("4", "5. OPERATING SECTORS, PRODUCTS & PLATFORM PORTFOLIO", [("chart_05_segment_margins_comparison.png", "Figure 7: Operating Sector Underlying Return on Sales (RoS %) Progression (FY2022A–H1 2026A).")]),
        ("5", "6. CUSTOMERS, CONTRACTING MODEL & GO-TO-MARKET", []),
        ("6", "7. INDUSTRY OVERVIEW & GEOPOLITICAL SPENDING BACKDROP", []),
        ("7", "8. COMPETITIVE LANDSCAPE & ECONOMIC MOAT", [("chart_16_peer_ev_ebitda_vs_margin.png", "Figure 8: Global Defense Primes — LTM EV/EBITDA vs. EBITDA Margin Positioning."),
                                                           ("chart_17_peer_forward_pe_benchmark.png", "Figure 9: Global Defense Primes — Forward P/E (NTM) Ranking vs. Peer Median.")]),
        ("8", "9. MARKET OPPORTUNITY (TAM / SAM / SOM)", []),
    ]
    for skey, title, charts_list in sec_map:
        add_heading_bar(doc, title)
        if skey in task1_secs:
            render_markdown_block(doc, task1_secs[skey])
        for cfn, ccap in charts_list:
            add_chart(doc, cfn, ccap)

    # =========================================================================
    # SECTION 10: FINANCIAL ANALYSIS & 3-STATEMENT MODEL (FY2022A–FY2030E)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "10. FINANCIAL ANALYSIS & INTEGRATED 3-STATEMENT PROJECTIONS (FY2022A–FY2030E)")
    add_body_para(doc, "Our integrated 9-tab IFRS financial model (BAES.L_Financial_Model_2026-11-30.xlsx, 1,389 live formulas, zero errors, zero balance-sheet plugs across Bear, Base, and Bull cases) projects BAE Systems through FY2030E anchored tightly to audited FY2022A–FY2025A results, H1 2026 actuals, and management's 12 November 2026 Market Update guidance.")
    add_body_para(doc, "A foundational modeling discipline for BAE Systems is strict separation of Management Alternative Performance Measures (APMs) from Statutory IFRS figures: (1) Group Sales (£30,662m FY25A; £33,323m FY26E) includes BAE's proportionate share of equity-accounted joint ventures (primarily 37.5% MBDA), whereas Statutory IFRS Revenue (£28,336m FY25A; £30,730m FY26E) excludes JV top-line; (2) Statutory IFRS Operating Profit (£2,925m FY25A; £3,323m FY26E) deducts acquired intangible amortisation (£414m FY25A, primarily Ball Aerospace / SMS, tapering to £240m by FY30E) and strictly expenses Share-Based Compensation (£174m FY25A, ~0.6% of revenue); and (3) Net Debt excludes IFRS 16 lease liabilities (£1,766m at H1 2026) consistent with both management credit reporting and DCF UFCF lease expense treatment.")

    all_cols = list(range(2, 11))
    all_hdrs = ["Line Item (£m)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    # Table 2: Segment Revenue Model
    rev_rows = [
        ["Electronic Systems"] + [fmt_m(ws_rev.cell(6, c).value) for c in all_cols],
        ["Platforms & Services"] + [fmt_m(ws_rev.cell(7, c).value) for c in all_cols],
        ["Air"] + [fmt_m(ws_rev.cell(8, c).value) for c in all_cols],
        ["Maritime"] + [fmt_m(ws_rev.cell(9, c).value) for c in all_cols],
        ["Cyber & Intelligence"] + [fmt_m(ws_rev.cell(10, c).value) for c in all_cols],
        ["HQ & Intra-Group Elim."] + [fmt_m(ws_rev.cell(11, c).value + ws_rev.cell(12, c).value) for c in all_cols],
        ["Total Group Sales (APM)"] + [fmt_m(ws_rev.cell(13, c).value) for c in all_cols],
        ["Less: JV Sales (MBDA, etc.)"] + [fmt_m(ws_rev.cell(17, c).value) for c in all_cols],
        ["Statutory IFRS Revenue"] + [fmt_m(ws_rev.cell(18, c).value) for c in all_cols],
        ["Order Backlog — Ending (£bn)"] + [f"£{ws_rev.cell(50, c).value:.1f}B" for c in all_cols],
    ]
    add_styled_table(doc, all_hdrs, rev_rows, bold_rows={6, 8, 9}, highlight_rows={6, 8}, font_size=7.4,
                     caption="Table 2: Operating Sector Sales, JV Reconciliation & Order Backlog (Base Case, £m)",
                     source="BAE Systems Five-Year Summary & Audited Financial Model (Revenue Model Tab)")

    # Table 3: Consolidated Income Statement
    is_rows = [
        ["Statutory IFRS Revenue"] + [fmt_m(ws_is.cell(6, c).value) for c in all_cols],
        ["Cost of Revenue"] + [fmt_m(ws_is.cell(8, c).value) for c in all_cols],
        ["Gross Profit"] + [fmt_m(ws_is.cell(9, c).value) for c in all_cols],
        ["Core OpEx (ex-D&A, incl. SBC)"] + [fmt_m(ws_is.cell(11, c).value) for c in all_cols],
        ["Dep. & Non-Acq. Amortisation"] + [fmt_m(ws_is.cell(12, c).value) for c in all_cols],
        ["Acquired Intangibles Amort."] + [fmt_m(ws_is.cell(13, c).value) for c in all_cols],
        ["JV Profit Share & Adjusting"] + [fmt_m(ws_is.cell(14, c).value) for c in all_cols],
        ["Operating Profit (IFRS EBIT)"] + [fmt_m(ws_is.cell(15, c).value) for c in all_cols],
        ["Operating Margin %"] + [fmt_p(ws_is.cell(16, c).value * 100) for c in all_cols],
        ["Net Finance Costs"] + [fmt_m(ws_is.cell(19, c).value) for c in all_cols],
        ["Profit Before Tax (EBT)"] + [fmt_m(ws_is.cell(20, c).value) for c in all_cols],
        ["Tax Expense"] + [fmt_m(ws_is.cell(21, c).value) for c in all_cols],
        ["Profit for the Year (Total)"] + [fmt_m(ws_is.cell(23, c).value) for c in all_cols],
        ["Net Income Attributable"] + [fmt_m(ws_is.cell(25, c).value) for c in all_cols],
        ["Statutory EBITDA (Memo)"] + [fmt_m(ws_is.cell(37, c).value) for c in all_cols],
        ["Group Underlying EBIT (APM)"] + [fmt_m(ws_is.cell(40, c).value) for c in all_cols],
        ["Underlying Basic EPS (p)"] + [f"{ws_is.cell(43, c).value:.1f}p" for c in all_cols],
        ["Statutory Diluted EPS (p)"] + [f"{ws_is.cell(32, c).value:.1f}p" for c in all_cols],
        ["Dividend per Share (p)"] + [f"{ws_is.cell(33, c).value:.1f}p" for c in all_cols],
    ]
    add_styled_table(doc, all_hdrs, is_rows, bold_rows={0, 2, 7, 13, 14, 15, 16, 17}, highlight_rows={7, 13, 16}, font_size=7.2,
                     caption="Table 3: Consolidated IFRS Income Statement & Underlying APM Reconciliation (Base Case, £m)",
                     source="BAE Systems Annual Reports & Audited Financial Model (Income Statement Tab)")

    add_chart(doc, "chart_07_ebit_reconciliation_bridge.png", "Figure 10: FY2025A Group Underlying EBIT (APM) to Statutory IFRS Operating Profit Waterfall.")
    add_chart(doc, "chart_08_margin_expansion_trajectory.png", "Figure 11: Multi-Year Margin Expansion Trajectory (EBITDA, Statutory EBIT, Underlying RoS & Net Margin).")
    add_chart(doc, "chart_09_eps_and_dps_compounding.png", "Figure 12: Underlying EPS, Statutory Diluted EPS & Progressive Dividend Compounding (GBp).")

    # Table 4: Cash Flow Statement & Balance Sheet Summary
    cf_rows = [
        ["Operating Cash Flow (IFRS CFO)"] + [fmt_m(ws_cf.cell(11, c).value) for c in all_cols],
        ["Capital Expenditures (PPE+Intang)"] + [fmt_m(ws_cf.cell(13, c).value) for c in all_cols],
        ["Dividends Received from JVs"] + [fmt_m(ws_cf.cell(14, c).value) for c in all_cols],
        ["Investing Cash Flow (CFI)"] + [fmt_m(ws_cf.cell(16, c).value) for c in all_cols],
        ["Share Repurchases (Buybacks)"] + [fmt_m(ws_cf.cell(21, c).value) for c in all_cols],
        ["Financing Cash Flow (CFF)"] + [fmt_m(ws_cf.cell(23, c).value) for c in all_cols],
        ["Ending Cash & Equivalents"] + [fmt_m(ws_cf.cell(28, c).value) for c in all_cols],
        ["Group Free Cash Flow (APM)"] + [fmt_m(ws_cf.cell(31, c).value) for c in all_cols],
        ["Total Assets (BS)"] + [fmt_m(ws_bs.cell(16, c).value) for c in all_cols],
        ["Gross Financial Debt (ex-Leases)"] + [fmt_m(ws_bs.cell(40, c).value) for c in all_cols],
        ["IFRS 16 Lease Liabilities"] + [fmt_m(ws_bs.cell(41, c).value) for c in all_cols],
        ["Net Debt / (Net Cash) ex-Leases"] + [fmt_m(ws_bs.cell(43, c).value) for c in all_cols],
        ["Total Equity (Incl. NCI)"] + [fmt_m(ws_bs.cell(35, c).value) for c in all_cols],
        ["Balance Sheet Check (A - L - E)"] + [f"{ws_bs.cell(37, c).value:.2f}" for c in all_cols],
    ]
    add_styled_table(doc, all_hdrs, cf_rows, bold_rows={0, 6, 7, 8, 11, 12, 13}, highlight_rows={7, 11, 13}, font_size=7.2,
                     caption="Table 4: Consolidated Cash Flow & Balance Sheet Summary (Base Case, £m — Zero Plugs)",
                     source="BAE Systems Annual Reports & Audited Financial Model (Cash Flow & Balance Sheet Tabs)")

    add_chart(doc, "chart_10_cash_flow_and_fcf_conversion.png", "Figure 13: Cash Flow Generation — IFRS CFO, CapEx & Group Free Cash Flow (FY2022A–FY2030E).")
    add_chart(doc, "chart_11_capital_allocation_breakdown.png", "Figure 14: Capital Allocation — Organic CapEx, Progressive Dividends & Share Repurchases.")
    add_chart(doc, "chart_12_net_debt_deleveraging_profile.png", "Figure 15: Post-Ball Aerospace Deleveraging Profile to Net Cash by FY2029E (Excl. IFRS 16 Leases).")

    # =========================================================================
    # SECTION 11: SCENARIO ANALYSIS (BEAR / BASE / BULL)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "11. SCENARIO ANALYSIS (BEAR / BASE / BULL) & PROBABILITY-WEIGHTED VALUE")
    add_body_para(doc, "We stress-test BAE Systems across three integrated operating and valuation scenarios governed by a single workbook-wide Case switch (Scenarios!C4). Across all three cases, accounting integrity holds strictly (Balance Sheet Check = 0.00 across all 9 years in Bear, Base, and Bull).")

    sc_hdrs = ["Metric", "Bear Case (20%)", "Base Case (60%)", "Bull Case (20%)", "Prob.-Weighted"]
    sc_rows = [
        ["5Y Group Sales CAGR (FY25A–FY30E)", "+4.8%", "+7.7%", "+9.7%", "+7.5%"],
        ["5Y IFRS Revenue CAGR (FY25A–FY30E)", "+4.5%", "+7.5%", "+9.5%", "+7.3%"],
        ["FY2026E Group Sales (£m)", f"{msum['Bear']['group_sales']['FY2026E']:,.0f}", f"{msum['Base']['group_sales']['FY2026E']:,.0f}", f"{msum['Bull']['group_sales']['FY2026E']:,.0f}", "33,275"],
        ["FY2026E Group FCF (APM, £m)", f"{msum['Bear']['group_fcf']['FY2026E']:,.0f}", f"{msum['Base']['group_fcf']['FY2026E']:,.0f}", f"{msum['Bull']['group_fcf']['FY2026E']:,.0f}", "2,924"],
        ["FY2030E Statutory Operating Margin %", f"{msum['Bear']['op_margin']['FY2030E']:.1f}%", f"{msum['Base']['op_margin']['FY2030E']:.1f}%", f"{msum['Bull']['op_margin']['FY2030E']:.1f}%", "13.3%"],
        ["FY2030E Statutory EBITDA (£m)", f"{msum['Bear']['ebitda']['FY2030E']:,.0f}", f"{msum['Base']['ebitda']['FY2030E']:,.0f}", f"{msum['Bull']['ebitda']['FY2030E']:,.0f}", "6,702"],
        ["FY2030E DCF UFCF (£m)", f"{msum['Bear']['dcf_ufcf']['FY2030E']:,.0f}", f"{msum['Base']['dcf_ufcf']['FY2030E']:,.0f}", f"{msum['Bull']['dcf_ufcf']['FY2030E']:,.0f}", "4,159"],
        ["Terminal Growth Rate (g) / Exit Mult.", "2.00% / 11.5x", "2.50% / 13.5x", "3.00% / 15.5x", "2.50% / 13.5x"],
        ["DCF Perpetuity Value (£ / GBp)", "£12.04 (1,204p)", "£21.80 (2,180p)", "£30.35 (3,035p)", "£21.56 (2,156p)"],
        ["Blended 12M Target (£ / GBp)", "£14.80 (1,480p)", "£21.70 (2,170p)", "£27.50 (2,750p)", "£21.48 (2,148p)"],
        ["Implied Upside / (Downside) vs. £19.29", "-23.3% (SELL)", "+12.5% (HOLD)", "+42.6% (BUY)", "+11.4% (HOLD)"],
    ]
    add_styled_table(doc, sc_hdrs, sc_rows, bold_rows={8, 9, 10}, highlight_rows={9, 10}, font_size=8.0,
                     caption="Table 5: Integrated Bear / Base / Bull Scenario Matrix & Probability-Weighted Expected Value",
                     source="Audited Financial Model (Scenarios & Valuation Summary Tabs; [ASSUMPTION])")

    add_chart(doc, "chart_14_scenario_revenue_comparison.png", "Figure 16: Scenario Analysis — Statutory IFRS Revenue Trajectory Across Bear, Base & Bull Cases.")
    add_chart(doc, "chart_15_scenario_ufcf_and_ebitda.png", "Figure 17: Scenario Comparison — FY2030E Cash Earnings & Blended 12-Month Target Prices.")

    # =========================================================================
    # SECTION 12: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "12. VALUATION ANALYSIS — WACC, DCF, SENSITIVITY, COMPS & FOOTBALL FIELD")
    add_body_para(doc, "We value BAE Systems plc using a blended standalone framework assigning 50% weight to our GBP-denominated DCF (Perpetuity Growth), 25% weight to Global Defense Prime NTM EV/EBITDA trading comparables, and 25% weight to NTM Underlying P/E comparables. Precedent M&A multiples (14.0x–16.0x LTM EBITDA -> £18.21–£20.97) are assigned 0% weight because the UK Government's Special Share ('Golden Share') legally precludes hostile foreign takeovers (>15% foreign ownership cap).")

    # WACC Table
    wacc_rows = [
        ["Risk-Free Rate (UK 10-Year Gilt, 2026-11-27)", "Rf", "5.10%", "Trading Economics / Bank of England"],
        ["Normalized Equity Beta (Adjusted 2Y–3Y vs. FTSE 100)", "β", "0.75", "Raw 5Y (-0.06) distorted by 2022 Ukraine surge [ASSUMPTION]"],
        ["Equity Risk Premium (UK/US Developed Blended)", "ERP", "4.80%", "Damodaran Nov 2026 implied ERP [ASSUMPTION]"],
        ["Cost of Equity (Ke = Rf + β × ERP)", "Ke", "8.70%", "5.10% + 0.75 × 4.80%"],
        ["Pre-Tax Cost of Debt (UK 10Y Gilt + 80 bps A3 Spread)", "Kd", "5.90%", "Moody's upgraded BAE to A3 Stable (5 Feb 2026)"],
        ["After-Tax Cost of Debt (Tc = 22.0% Blended Tax Rate)", "Kd(1-T)", "4.60%", "Management FY26E guided ETR c.22%"],
        ["Equity Weight (Market Cap £57,027m / Gross Cap £64,414m)", "We", "88.53%", "Gross capitalization E + D + P (ex-NCI)"],
        ["Gross Financial Debt Weight (£7,387m / £64,414m)", "Wd", "11.47%", "H1 2026 Gross Loans (ex-IFRS 16 leases)"],
        ["Weighted Average Cost of Capital (GBP WACC)", "WACC", "8.23%", "Currency-matched to GBP IFRS UFCFs"],
    ]
    add_styled_table(doc, ["WACC Component", "Symbol", "Value", "Source / Rationale"], wacc_rows,
                     bold_rows={3, 5, 8}, highlight_rows={8}, font_size=8.0,
                     caption="Table 6: GBP Gross-Capitalization WACC Build (As of 2026-11-27)",
                     source="Audited Financial Model (WACC Tab), Trading Economics & Moody's")

    # DCF Bridge Table
    dcf_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E, mid-year t=0.5..4.5)", f"£{ws_dcf['C45'].value:,.0f}m", f"£{ws_dcf['D45'].value:,.0f}m"],
        ["Terminal Year Metric (FY30E UFCF / FY30E EBITDA)", f"£{ws_dcf['C46'].value:,.0f}m", f"£{ws_dcf['D46'].value:,.0f}m"],
        ["Undiscounted Terminal Value (g=2.50% / 13.5x Exit)", f"£{ws_dcf['C47'].value:,.0f}m", f"£{ws_dcf['D47'].value:,.0f}m"],
        ["Terminal Value Discount Period", "4.5 yrs (mid-yr)", "5.0 yrs (strict EOY)"],
        ["Present Value of Terminal Value", f"£{ws_dcf['C49'].value:,.0f}m", f"£{ws_dcf['D49'].value:,.0f}m"],
        ["Implied Enterprise Value (EV)", f"£{ws_dcf['C50'].value:,.0f}m", f"£{ws_dcf['D50'].value:,.0f}m"],
        ["Terminal Value % of EV (Diagnostic — Not Tuned)", f"{ws_dcf['C51'].value*100:.1f}%", f"{ws_dcf['D51'].value*100:.1f}%"],
        ["Less: Gross Financial Debt (H1 2026, ex-IFRS 16 Leases)", "(£7,387m)", "(£7,387m)"],
        ["Less: Non-Controlling Interests (H1 2026 Book Value)", "(£172m)", "(£172m)"],
        ["Plus: Cash & Cash Equivalents (H1 2026)", "£4,200m", "£4,200m"],
        ["Plus: Non-Operating Equity Investments (MBDA in UFCF -> £0)", "£0m", "£0m"],
        ["Implied Equity Value (£m)", f"£{ws_dcf['C57'].value:,.0f}m", f"£{ws_dcf['D57'].value:,.0f}m"],
        ["Fully Diluted Shares (2,922.3M Basic + 34.0M IAS 33 Awards)", "2,956.3M", "2,956.3M"],
        ["Implied Share Price (GBP £ / GBp)", f"£{ws_dcf['C59'].value:.2f} ({ws_dcf['C60'].value:,.0f}p)", f"£{ws_dcf['D59'].value:.2f} ({ws_dcf['D60'].value:,.0f}p)"],
        ["Implied Upside vs. Current £19.29 (1,929p)", f"+{ws_dcf['C61'].value*100:.1f}%", f"+{ws_dcf['D61'].value*100:.1f}%"],
    ]
    add_styled_table(doc, ["DCF Valuation Component (Base Case)", "Perpetuity (Primary)", "Exit Multiple (Cross-Check)"], dcf_rows,
                     bold_rows={4, 5, 11, 13, 14}, highlight_rows={5, 13}, font_size=8.0,
                     caption="Table 7: Base Case DCF Valuation Bridge (GBP £m & Per-Share GBP/GBp)",
                     source="Audited Financial Model (DCF Tab); Implied Perpetuity Exit Multiple = 11.1x FY30E EBITDA")

    add_body_para(doc, "Terminal Value Concentration Disclosure: Perpetuity Terminal Value represents 78.8% of Enterprise Value, above the 50%–70% mature-company diagnostic benchmark. Rather than artificially manipulating WACC or terminal growth g, we retain our fundamental assumptions: BAE Systems is executing peak organic capex (£1.17bn–£1.30bn/yr) in FY26E–FY30E ahead of multi-decade SSN-AUKUS, GCAP, and Type 26 production cash flows. Importantly, our perpetuity TV implies a conservative 11.1x FY30E EV/EBITDA exit multiple — a 3.6x discount to today's 14.7x peer median.")

    add_chart(doc, "chart_18_wacc_and_ufcf_pv_breakdown.png", "Figure 18: Base Case DCF Enterprise Value Decomposition & Equity Bridge (£ Billions).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 19: Core Priority — Live 5×5 DCF Sensitivity Heatmap (WACC × Terminal Growth Rate, £ & GBp).")

    # Comparable Companies Table
    comp_hdrs = ["Company", "Ticker", "Mkt Cap (£m)", "EV (£m)", "EBITDA Mgn", "LTM EV/Rev", "LTM EV/EBITDA", "NTM EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in range(8, 18):
        comp_rows.append([
            ws_comp.cell(r, 1).value,
            ws_comp.cell(r, 2).value,
            f"{ws_comp.cell(r, 4).value:,.0f}",
            f"{ws_comp.cell(r, 5).value:,.0f}",
            f"{ws_comp.cell(r, 9).value*100:.1f}%",
            f"{ws_comp.cell(r, 10).value:.1f}x",
            f"{ws_comp.cell(r, 11).value:.1f}x",
            f"{ws_comp.cell(r, 12).value:.1f}x",
            f"{ws_comp.cell(r, 13).value:.1f}x",
        ])
    for r, lbl in [(19, "Maximum"), (20, "75th Percentile"), (21, "Peer Median"), (22, "25th Percentile"), (23, "Minimum")]:
        comp_rows.append([
            lbl, "—", "—", "—",
            f"{ws_comp.cell(r, 9).value*100:.1f}%",
            f"{ws_comp.cell(r, 10).value:.1f}x",
            f"{ws_comp.cell(r, 11).value:.1f}x",
            f"{ws_comp.cell(r, 12).value:.1f}x",
            f"{ws_comp.cell(r, 13).value:.1f}x",
        ])
    comp_rows.append([
        "BAE Systems plc (FY26E/NTM)", "BA.L",
        f"{ws_comp.cell(25, 4).value:,.0f}", f"{ws_comp.cell(25, 5).value:,.0f}",
        f"{ws_comp.cell(25, 9).value*100:.1f}%", f"{ws_comp.cell(25, 10).value:.1f}x",
        f"{ws_comp.cell(25, 11).value:.1f}x", f"{ws_comp.cell(25, 12).value:.1f}x", f"{ws_comp.cell(25, 13).value:.1f}x",
    ])
    add_styled_table(doc, comp_hdrs, comp_rows, bold_rows={12, 15}, highlight_rows={12, 15}, font_size=7.4,
                     caption="Table 8: Global Defense Prime Comparable Companies (GBP Millions Equivalent, as of 2026-11-27/30)",
                     source="Yahoo Finance (converted at GBP/USD 1.3065, GBP/EUR 1.1976) & Comparable Companies Tab")

    # Valuation Reconciliation Table
    val_hdrs = ["Methodology", "Low (£ / p)", "Base (£ / p)", "High (£ / p)", "Weight", "Weighted (£)"]
    val_rows = []
    for r in [15, 16, 17, 18, 19, 20]:
        val_rows.append([
            ws_val.cell(r, 1).value,
            f"£{ws_val.cell(r, 2).value:.2f} ({ws_val.cell(r, 5).value:,.0f}p)",
            f"£{ws_val.cell(r, 3).value:.2f} ({ws_val.cell(r, 6).value:,.0f}p)",
            f"£{ws_val.cell(r, 4).value:.2f} ({ws_val.cell(r, 7).value:,.0f}p)",
            f"{ws_val.cell(r, 8).value*100:.0f}%",
            f"£{ws_val.cell(r, 9).value:.2f}",
        ])
    val_rows.append([
        "Blended 12M Target (Rounded: £21.70 / 2,170p)",
        f"£{ws_val.cell(21, 2).value:.2f} ({ws_val.cell(21, 5).value:,.0f}p)",
        f"£{ws_val.cell(21, 3).value:.2f} ({ws_val.cell(21, 6).value:,.0f}p)",
        f"£{ws_val.cell(21, 4).value:.2f} ({ws_val.cell(21, 7).value:,.0f}p)",
        "100%",
        f"£{ws_val.cell(21, 9).value:.2f}",
    ])
    add_styled_table(doc, val_hdrs, val_rows, bold_rows={0, 1, 2, 6}, highlight_rows={6}, font_size=7.8,
                     caption="Table 9: Multi-Methodology Valuation Summary & Blended 12-Month Price Target",
                     source="Audited Financial Model (Valuation Summary Tab); Current Price £19.29 (1,929p) -> +12.5% HOLD")

    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 20: Core Priority — Multi-Methodology Valuation Football Field (GBp / Pence per Share).")

    # =========================================================================
    # SECTION 13: COMPREHENSIVE RISK ASSESSMENT (TASK 1 PROSE)
    # =========================================================================
    doc.add_page_break()
    add_heading_bar(doc, "13. COMPREHENSIVE RISK ASSESSMENT")
    if "9" in task1_secs:
        render_markdown_block(doc, task1_secs["9"])

    # =========================================================================
    # APPENDIX A & B: DATA SOURCES & DISCLOSURES
    # =========================================================================
    add_heading_bar(doc, "APPENDIX A: DATA SOURCES & PRIMARY FILINGS")
    if "10" in task1_secs:
        render_markdown_block(doc, task1_secs["10"])

    add_heading_bar(doc, "APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS")
    disclaimers = [
        "**Draft Status & Internal Review Only:** This document is staged strictly as a DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections, scenario parameters, valuation multiples, and assumptions tagged [ASSUMPTION] require independent verification and sign-off by [ANALYST NAME — REVIEW REQUIRED] prior to any external distribution.",
        "**Not Personalized Investment Advice:** This report does not constitute an offer to sell, a solicitation of an offer to buy, or personalized investment advice regarding BAE Systems plc (LSE: BA.L / BAES.L) or any peer security mentioned herein. Investing in equities involves substantial risk, including potential loss of principal.",
        "**Accounting Basis & Currency Precision:** BAE Systems plc is a UK-domiciled non-SEC issuer reporting under UK-adopted International Financial Reporting Standards (IFRS) in Pounds Sterling (GBP £m). London Stock Exchange shares (BA.L) trade in British pence (GBp / p, where £1.00 = 100p). Management Alternative Performance Measures (Group Sales, Underlying EBIT, Underlying EPS, Free Cash Flow) are explicitly separated from and reconciled to Statutory IFRS measures throughout this report and accompanying Excel model.",
        "**Rating System Definition:** BUY: >= +15.0% expected 12-month return; HOLD: -10.0% to +15.0% expected 12-month return; SELL: <= -10.0% expected 12-month return. Ratings are evaluated solely on fundamental risk-adjusted total return potential relative to the 12-month Price Target.",
        "**Analyst Sign-Off Placeholder:** [ANALYST NAME — REVIEW REQUIRED] | Review Date: [DATE] | Compliance Status: DRAFT."
    ]
    for d in disclaimers:
        add_bullet_para(doc, d, bullet_char="• ")

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved institutional DOCX report to {OUT_DOCX}")


if __name__ == "__main__":
    main()
