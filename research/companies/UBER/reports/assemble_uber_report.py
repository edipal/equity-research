#!/usr/bin/env python3
"""
Programmatic DOCX assembler for Uber Technologies, Inc. (NYSE: UBER)
Task 5 — Institutional Initiating Coverage Report Draft (~30-45 pages).

Reads directly from:
  - Audited UBER_Financial_Model_2026-11-30.xlsx (data_only=True)
  - UBER_Research_Document_2026-11-30.md (Task 1 verbatim prose)
  - UBER_Valuation_Analysis_2026-11-30.md (Task 3 synthesis)
  - 20 institutional 300 DPI PNG charts in reports/charts/
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
UBER_DIR = REPO_ROOT / "research" / "companies" / "UBER"
MODEL_PATH = UBER_DIR / "models" / "UBER_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = UBER_DIR / "reports" / "UBER_Research_Document_2026-11-30.md"
VAL_MD = UBER_DIR / "reports" / "UBER_Valuation_Analysis_2026-11-30.md"
CHART_DIR = UBER_DIR / "reports" / "charts"
OUT_DOCX = UBER_DIR / "reports" / "UBER_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
DARK_NAVY_HEX = "17365D"
SUBHDR_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
ZEBRA_HEX = "F5F7FA"
WARN_HEX = "FFF2CC"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x17, 0x36, 0x5D)
BLACK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
GREY_RGB = RGBColor(0x55, 0x55, 0x55)
GREEN_RGB = RGBColor(0x1E, 0x7E, 0x34)
RED_RGB = RGBColor(0xB0, 0x2A, 0x37)


def set_cell_shading(cell, hex_color: str) -> None:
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


def set_table_borders(table, color="D0D7DE") -> None:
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


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=BLACK_RGB, base_bold: bool = False) -> None:
    """Convert markdown **bold**, *italic*, and `code` cleanly into native Word runs (ZERO raw markdown tokens)."""
    # Strip any stray backticks
    clean = text.replace("`", "")
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        is_b = base_bold
        is_i = False
        body = tok
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            is_b = True
            body = tok[2:-2]
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            is_i = True
            body = tok[1:-1]
        r = p.add_run(body)
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.bold = is_b
        r.font.italic = is_i
        r.font.color.rgb = base_color


def add_p(doc: Document, text: str, *, size: float = 9.5, bold: bool = False, italic: bool = False,
          color=BLACK_RGB, space_before: float = 0, space_after: float = 4.5,
          align=WD_ALIGN_PARAGRAPH.LEFT, keep_with_next: bool = False) -> None:
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    p.paragraph_format.keep_with_next = keep_with_next
    if italic and "**" not in text:
        r = p.add_run(text.replace("`", ""))
        r.font.name = "Calibri"; r.font.size = Pt(size); r.font.bold = bold
        r.font.italic = True; r.font.color.rgb = color
    else:
        add_formatted_runs(p, text, base_size=size, base_color=color, base_bold=bold)
    return p


def add_sec_heading(doc: Document, title: str, *, page_break: bool = False) -> None:
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_sub_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = DARK_RGB


def add_bullet(doc: Document, text: str, marker: str = "■ ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1.5)
    p.paragraph_format.space_after = Pt(3.5)
    p.paragraph_format.line_spacing = 1.12
    rm = p.add_run(marker)
    rm.font.name = "Calibri"; rm.font.size = Pt(9.0); rm.font.bold = True; rm.font.color.rgb = NAVY_RGB
    add_formatted_runs(p, text, base_size=9.3, base_color=BLACK_RGB)


def add_chart(doc: Document, filename: str, caption: str, width_in: float = 5.85) -> None:
    img_path = CHART_DIR / filename
    if not img_path.exists():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(img_path), width=Inches(min(width_in, 6.0)))
    add_p(doc, caption, size=8.0, italic=True, color=GREY_RGB, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=6)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None,
                     right_cols: set[int] | None = None,
                     bold_rows: set[int] | None = None,
                     total_rows: set[int] | None = None,
                     font_size: float = 8.2,
                     caption: str | None = None) -> None:
    if caption:
        add_p(doc, caption, size=8.8, bold=True, color=DARK_RGB, space_before=5, space_after=2, keep_with_next=True)
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    right_cols = right_cols or set(range(1, len(headers)))
    bold_rows = bold_rows or set()
    total_rows = total_rows or set()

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
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # Data rows
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_tot = i in total_rows
        is_bld = is_tot or (i in bold_rows)
        bg = TOTAL_HEX if is_tot else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Calibri"; r.font.size = Pt(font_size); r.font.bold = is_bld
            r.font.color.rgb = DARK_RGB if is_tot else BLACK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0); p_sp.paragraph_format.space_after = Pt(3)


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Parse Task 1 markdown into section title -> list of lines."""
    lines = md_path.read_text().splitlines()
    sections: dict[str, list[str]] = {}
    cur = "PREAMBLE"
    sections[cur] = []
    for line in lines:
        if line.startswith("## "):
            cur = line[3:].strip()
            sections[cur] = []
        else:
            sections[cur].append(line)
    return sections


def render_md_section_body(doc: Document, lines: list[str]) -> None:
    """Render markdown paragraphs, subheadings, numbered/bulleted lists, and tables cleanly into DOCX."""
    i = 0
    n = len(lines)
    while i < n:
        s = lines[i].strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("### "):
            add_sub_heading(doc, s[4:].strip())
            i += 1
            continue
        if s.startswith("#### "):
            add_p(doc, s[5:].strip(), size=10.0, bold=True, color=NAVY_RGB, space_before=5, space_after=2, keep_with_next=True)
            i += 1
            continue
        # Markdown table
        if s.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "") for c in s.strip("|").split("|")]
            i += 2
            trows = []
            while i < n and lines[i].strip().startswith("|"):
                trows.append([c.strip().replace("**", "").replace("*", "") for c in lines[i].strip().strip("|").split("|")])
                i += 1
            # Right-align numeric-looking columns
            rc = set()
            if trows:
                for col_j in range(1, len(hdrs)):
                    sample = trows[0][col_j] if col_j < len(trows[0]) else ""
                    if any(ch.isdigit() for ch in sample) and len(sample) <= 18:
                        rc.add(col_j)
            add_styled_table(doc, hdrs, trows, right_cols=rc, font_size=7.8)
            continue
        # Bullets
        if s.startswith("- ") or s.startswith("* "):
            add_bullet(doc, s[2:].strip())
            i += 1
            continue
        # Numbered list
        m_num = re.match(r"^(\d+)\.\s+(.*)$", s)
        if m_num:
            add_bullet(doc, m_num.group(2).strip(), marker=f"{m_num.group(1)}. ")
            i += 1
            continue
        # Regular paragraph
        add_p(doc, s)
        i += 1


def add_page_number_to_run(run) -> None:
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1); run._r.append(instrText); run._r.append(fldChar2); run._r.append(fldChar3)


def build_docx() -> None:
    wb = load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads((UBER_DIR / "data" / "model_outputs_snapshot.json").read_text())
    md_sec = parse_md_sections(RESEARCH_MD)

    doc = Document()
    # Page setup: dense institutional margins (0.65" L/R, 0.60" T/B -> usable width = 7.20")
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header (pages 2+)
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("UBER TECHNOLOGIES, INC. (NYSE: UBER)  |  INITIATING COVERAGE  |  BUY ($85.00 TARGET)  |  DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"; hr.font.size = Pt(7.5); hr.font.color.rgb = GREY_RGB
        # Running footer (pages 2+)
        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr1 = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  2026-11-30  |  Page ")
        fr1.font.name = "Calibri"; fr1.font.size = Pt(7.5); fr1.font.color.rgb = GREY_RGB
        fr_pg = fp.add_run()
        fr_pg.font.name = "Calibri"; fr_pg.font.size = Pt(7.5); fr_pg.font.color.rgb = GREY_RGB
        add_page_number_to_run(fr_pg)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (INITIATING COVERAGE)
    # =========================================================================
    # Top Draft Warning Strip
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.cell(0, 0)
    c_dr.width = Inches(7.20)
    set_cell_shading(c_dr, WARN_HEX)
    set_cell_margins(c_dr, top=30, bottom=30, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  [ANALYST NAME — REVIEW REQUIRED]")
    r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.bold = True; r_dr.font.color.rgb = RED_RGB

    # Masthead Banner (Dark Navy)
    t_mast = doc.add_table(rows=1, cols=2)
    t_mast.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_m1, c_m2 = t_mast.cell(0, 0), t_mast.cell(0, 1)
    c_m1.width = Inches(5.00); c_m2.width = Inches(2.20)
    set_cell_shading(c_m1, DARK_NAVY_HEX); set_cell_shading(c_m2, NAVY_HEX)
    set_cell_margins(c_m1, top=80, bottom=80, left=100, right=80)
    set_cell_margins(c_m2, top=80, bottom=80, left=80, right=100)
    p1 = c_m1.paragraphs[0]
    p1.paragraph_format.space_before = Pt(0); p1.paragraph_format.space_after = Pt(2)
    r_ic = p1.add_run("INITIATING COVERAGE  |  GLOBAL INTERNET & MOBILITY\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.5); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = p1.add_run("Uber Technologies, Inc. (NYSE: UBER)\n")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(17.0); r_co.font.bold = True; r_co.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r_sub = p1.add_run("AV Fear Creates Compelling Entry Into a Compounding $226B Gross Bookings & $10.4B FCF Network")
    r_sub.font.name = "Calibri"; r_sub.font.size = Pt(9.5); r_sub.font.italic = True; r_sub.font.color.rgb = RGBColor(0xE8, 0xF1, 0xFA)

    p2 = c_m2.paragraphs[0]
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.space_before = Pt(0); p2.paragraph_format.space_after = Pt(0)
    r_rt = p2.add_run("RATING: BUY\n")
    r_rt.font.name = "Calibri"; r_rt.font.size = Pt(15.0); r_rt.font.bold = True; r_rt.font.color.rgb = RGBColor(0x7D, 0xFF, 0xB3)
    r_tp = p2.add_run("12M Target Price: $85.00\nCurrent Price: $66.63\nImplied Upside: +27.6%\n")
    r_tp.font.name = "Calibri"; r_tp.font.size = Pt(9.2); r_tp.font.bold = True; r_tp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r_dt = p2.add_run("Report Date: 2026-11-30\nClose: 2026-11-27")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.0); r_dt.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    # Compact Market & Valuation Snapshot Strip on Page 1
    p_gap = doc.add_paragraph(); p_gap.paragraph_format.space_before = Pt(2); p_gap.paragraph_format.space_after = Pt(2)
    snap_headers = ["Market Metric", "Value", "Balance Sheet & EV Bridge (Q3 26)", "Value", "Valuation & Scenario Summary", "Value"]
    snap_rows = [
        ["Current Price (2026-11-27)", "$66.63", "Diluted Market Cap (2,108.6M sh)", "$140,499M", "Blended 12M Target (Unrounded)", "$85.00 ($85.45)"],
        ["52-Week Trading Range", "$63.29 - $92.78", "Gross Debt (excl. Op. Leases)", "$15,664M", "DCF Perpetuity (50% Wt, g=2.75%)", "$80.81"],
        ["LTM Q3 2026 Gross Bookings", "$225,701M", "Unrestricted Cash & ST Inv.*", "$10,068M", "DCF Exit Mult. (25% Wt, 13.0x)", "$95.57"],
        ["LTM Q3 2026 GAAP Revenue", "$56,526M", "Non-Op Equity Investments", "$11,473M", "Trading Comps (25% Wt, 16.0x)", "$84.61"],
        ["LTM Core EV / GAAP EBITDA", "17.4x (Peer: 19.9x)", "Core Operating EV (+$1.3B NCI)", "$135,926M", "WACC (Gross-Cap) / Bear-Bull", "10.29% | $36-$133"],
    ]
    add_styled_table(doc, snap_headers, snap_rows, col_widths=[1.45, 0.95, 1.55, 0.85, 1.55, 0.85],
                     right_cols={1, 3, 5}, font_size=7.6)

    # Page 1 Figure 1 + 4 Quantified Thesis Bullets
    add_chart(doc, "chart_01_stock_price_performance.png",
              "Figure 1: UBER 3-Year Share Price vs. S&P 500, 52-Week Range ($63.29-$92.78) & $85.00 12M Target Price (yfinance, 2026-11-27).",
              width_in=5.45)

    add_bullet(doc, "**Initiating at BUY with an $85.00 12-Month Target Price (+27.6% Upside):** Trading near its 52-week low ($63.29) at 17.4x LTM Core EV/GAAP EBITDA (12.5x FY27E), UBER prices in severe robotaxi disintermediation while ignoring 5 straight quarters of 20%+ Gross Bookings growth ($225.7B LTM) and $10.4B in LTM Free Cash Flow.")
    add_bullet(doc, "**Structural Margin Inflection With SBC Strictly Expensed:** Backed by 55 million Uber One members (>50% of total GB; 70% of Delivery GB) and a $10B+ annualized ads/promotions run-rate, GAAP Operating Income (SBC expensed) scales from $5,565M (10.7%, FY25A) to $7,205M (12.4%, FY26E) and $18,759M (20.4%, FY30E). The 2026 UK gross-to-net revenue reset (-$3.2B 9M26 revenue, $0 EBIT drag) laps cleanly in Q1 2027.")
    add_bullet(doc, "**Neutral Multi-Partner AV Aggregator Solves Robotaxi Utilization:** Commercial AV deployment is accelerating (~700 driverless vehicles exiting 2026 -> >2,000 in 2027 across Waymo, Lucid/Nuro, WeRide, Avride, Wayve/Nissan, Baidu, Momenta & NVIDIA). Our Bear Case ($36.28) honestly models Waymo/Tesla disintermediation; our Base Case ($85.45) & Bull Case ($132.88) reflect hybrid aggregation and TAM expansion.")
    add_bullet(doc, "**Accounting Rigor & Capital Return:** We strictly exclude $11,372M of Restricted Cash/Investments pledged for $13,709M of insurance reserves from Net Debt, explicitly itemize $11,473M of Non-Operating Equity Stakes ($5.44/sh: Delivery Hero 24.99%, Didi, Grab, Aurora, Lime/Wayve), and highlight $15.0B remaining buyback capacity plus unmodeled upside from pending Delivery Hero (~EUR 13B, 87.13% tendered Nov 27, 2026) and ezCater ($2.3B) acquisitions.")

    # Compact Financial Summary Table on Page 1 / Top of Page 2
    p_cols = ["FY2023A", "FY2024A", "FY2025A", "LTM_Q3_2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    p_hdrs = ["Metric ($M, ex. EPS)", "FY23A", "FY24A", "FY25A", "LTM Q3 26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fin_sum_rows = [
        ["Gross Bookings"] + [f"${snap['rev_model']['tot_gb'][k]:,.0f}" for k in p_cols],
        ["GAAP Revenue"] + [f"${snap['is']['rev'][k]:,.0f}" for k in p_cols],
        ["GAAP EBIT (SBC Exp.)"] + [f"${snap['is']['ebit'][k]:,.0f}" for k in p_cols],
        ["GAAP EBIT Margin %"] + [f"{snap['is']['ebit_m'][k]*100:.1f}%" for k in p_cols],
        ["Non-GAAP Adj. EBITDA"] + [f"${snap['is']['adj_ebitda'][k]:,.0f}" for k in p_cols],
        ["GAAP Net Income (Uber)"] + [f"${snap['is']['ni_uber'][k]:,.0f}" for k in p_cols],
        ["GAAP Diluted EPS ($)"] + [f"${snap['is']['dil_eps'][k]:.2f}" for k in p_cols],
        ["Levered Free Cash Flow"] + [f"${snap['cf']['fcf'][k]:,.0f}" for k in p_cols],
    ]
    add_styled_table(doc, p_hdrs, fin_sum_rows, col_widths=[1.48] + [0.635]*9,
                     bold_rows={1, 2, 4, 6, 7}, total_rows={1, 7}, font_size=7.4,
                     caption="Table 1: Financial Summary — Historical Actuals (FY23A-LTM Q3 26A) & Base Case Forecast (FY26E-FY30E) [ASSUMPTION]")

    # =========================================================================
    # SECTION 1: INVESTMENT THESIS & EXECUTIVE OVERVIEW
    # =========================================================================
    add_sec_heading(doc, "1. Investment Thesis & Key Debates", page_break=True)
    render_md_section_body(doc, md_sec.get("EXECUTIVE SUMMARY", []))

    add_sub_heading(doc, "The Central Debate: Autonomous Vehicle Aggregator vs. First-Party Disintermediation")
    add_p(doc, "Uber's ~28% pullback from its 52-week high of $92.78 to $66.63 reflects acute investor anxiety that vertically integrated autonomous vehicle (AV) leaders — principally Alphabet's Waymo One and Tesla's planned Cybercab / Unsupervised FSD network — will bypass ridesharing marketplaces and capture Mobility profits directly. We examine this risk rigorously rather than dismissing it. Our Bear Case ($36.28/sh, 20% probability) explicitly models first-party AV disintermediation compressing Mobility Gross Bookings growth to 3.5%-8.0% and eroding Mobility take rate by 300 bps to 23.0% by FY2030E.")
    add_p(doc, "However, our Base Case ($85.45/sh, 60% probability) concludes that structural marketplace economics strongly favor a multi-partner hybrid network over fragmented standalone AV apps. Urban ride-hailing demand exhibits 5x-10x intraday and weekly peak-to-trough volatility; a capital-intensive standalone robotaxi fleet sized for Friday-night peaks suffers crippling off-peak underutilization, whereas sizing for base-load demand causes unacceptable peak wait times. Connecting to Uber's 215 million MAPCs allows third-party AV fleets to run near-continuous base-load utilization while Uber's flexible human driver pool absorbs demand surges. Critically, Uber is not reliant on any single AV partner: management has assembled 15+ commercial and OEM alliances spanning Waymo (Austin/Atlanta), Lucid + Nuro (targeting 20,000+ robotaxis), WeRide (UAE), Avride (Dallas), Wayve + Nissan (UK/Europe), Baidu (Middle East), Momenta (Europe), Pony.ai, May Mobility, Rivian, Mercedes-Benz, and NVIDIA DRIVE AGX Hyperion, guiding to ~700 fully driverless vehicles on Uber exiting 2026 and >2,000 in 2027 (Q3 2026 Earnings Release, 2026-11-04).")

    # =========================================================================
    # SECTIONS 2-6: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT + CHARTS)
    # =========================================================================
    add_sec_heading(doc, "2. Company Overview & Business Model", page_break=True)
    render_md_section_body(doc, md_sec.get("1. COMPANY OVERVIEW", []))
    add_chart(doc, "chart_02_gross_bookings_trajectory.png", "Figure 2: Gross Bookings by Operating Segment & YoY Growth (FY2023A-FY2030E).")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", "Figure 3: GAAP Revenue by Operating Segment — Mobility, Delivery & Freight (FY2023A-FY2030E).")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", "Figure 4: GAAP Revenue by Geographic Region (ASC 280) — FY2023A-FY2030E.")
    add_chart(doc, "chart_05_segment_take_rates.png", "Figure 5: Mobility & Delivery Take Rate Trajectory (UK Net-Accounting Reset & Advertising Expansion).")
    add_chart(doc, "chart_06_mapcs_and_trips_scale.png", "Figure 6: Platform Engagement — MAPCs (Millions) & Annual Trips (Billions), FY2023A-FY2030E.")
    add_chart(doc, "chart_07_quarterly_gross_bookings_momentum.png", "Figure 7: Quarterly Gross Bookings Momentum (Q1 2024 - Q3 2026A + Q4 2026E Guidance Midpoint $64.25B).")

    add_sec_heading(doc, "3. Company History & Strategic Evolution", page_break=True)
    render_md_section_body(doc, md_sec.get("2. COMPANY HISTORY", []))

    add_sec_heading(doc, "4. Management Team & Corporate Governance", page_break=True)
    render_md_section_body(doc, md_sec.get("3. MANAGEMENT TEAM & CORPORATE GOVERNANCE", []))

    add_sec_heading(doc, "5. Products, Ecosystem & Go-to-Market Strategy", page_break=True)
    render_md_section_body(doc, md_sec.get("4. PRODUCTS & SERVICES", []))
    add_sub_heading(doc, "Customers & Go-to-Market Advantage")
    render_md_section_body(doc, md_sec.get("5. CUSTOMERS & GO-TO-MARKET STRATEGY", []))

    add_sec_heading(doc, "6. Industry Overview, Competitive Landscape & TAM", page_break=True)
    render_md_section_body(doc, md_sec.get("6. INDUSTRY OVERVIEW", []))
    add_sub_heading(doc, "Competitive Landscape & Sustainable Moats")
    render_md_section_body(doc, md_sec.get("7. COMPETITIVE LANDSCAPE", []))
    add_sub_heading(doc, "Total Addressable Market (TAM) Opportunity")
    render_md_section_body(doc, md_sec.get("8. MARKET OPPORTUNITY (TAM)", []))

    # =========================================================================
    # SECTION 7: FINANCIAL MODELING, ACCOUNTING RIGOR & PROJECTIONS (TASK 2)
    # =========================================================================
    add_sec_heading(doc, "7. Financial Analysis, Accounting Rigor & Projections", page_break=True)
    add_p(doc, "Our integrated 9-tab 3-statement financial model (UBER_Financial_Model_2026-11-30.xlsx, 1,404 live formulas, 0 errors, 0.00 balance check across Bear/Base/Bull) anchors on audited FY2023A-FY2025A Form 10-K actuals and Q3 2026 Form 10-Q LTM run-rates, projecting standalone Uber through FY2030E (excluding unclosed Delivery Hero and ezCater acquisitions until regulatory closing).")

    # Full Income Statement Table from Excel
    is_rows = [
        ["Total Revenue"] + [f"${snap['is']['rev'][k]:,.0f}" for k in p_cols],
        ["  YoY Revenue Growth %"] + ["—"] + [f"{snap['is']['rev_g'][k]*100:.1f}%" for k in p_cols[1:]],
        ["Cost of Revenue (excl. D&A)"] + [f"${snap['is']['cogs'][k]:,.0f}" for k in p_cols],
        ["Gross Profit (excl. D&A)"] + [f"${snap['is']['gp'][k]:,.0f}" for k in p_cols],
        ["  Gross Margin % (excl. D&A)"] + [f"{snap['is']['gm'][k]*100:.1f}%" for k in p_cols],
        ["Operations & Support"] + [f"${snap['is']['ops_sup'][k]:,.0f}" for k in p_cols],
        ["Sales & Marketing"] + [f"${snap['is']['sm'][k]:,.0f}" for k in p_cols],
        ["Research & Development"] + [f"${snap['is']['rd'][k]:,.0f}" for k in p_cols],
        ["General & Administrative"] + [f"${snap['is']['ga'][k]:,.0f}" for k in p_cols],
        ["Depreciation & Amortization"] + [f"${snap['is']['da'][k]:,.0f}" for k in p_cols],
        ["GAAP Operating Income (EBIT)"] + [f"${snap['is']['ebit'][k]:,.0f}" for k in p_cols],
        ["  GAAP EBIT Margin %"] + [f"{snap['is']['ebit_m'][k]*100:.1f}%" for k in p_cols],
        ["Interest Expense"] + [f"${snap['is']['int_exp'][k]:,.0f}" for k in p_cols],
        ["Interest Income"] + [f"${snap['is']['int_inc'][k]:,.0f}" for k in p_cols],
        ["Other Income / (Expense), net"] + [f"${snap['is']['other'][k]:,.0f}" for k in p_cols],
        ["Pre-Tax Income (EBT)"] + [f"${snap['is']['ebt'][k]:,.0f}" for k in p_cols],
        ["Income Tax Expense / (Benefit)"] + [f"${snap['is']['tax'][k]:,.0f}" for k in p_cols],
        ["GAAP Net Income (Attr. to Uber)"] + [f"${snap['is']['ni_uber'][k]:,.0f}" for k in p_cols],
        ["Diluted Weighted-Avg Shares (M)"] + [f"{snap['is']['dil_shares'][k]:,.1f}" for k in p_cols],
        ["GAAP Diluted EPS ($)"] + [f"${snap['is']['dil_eps'][k]:.2f}" for k in p_cols],
        ["Memo: GAAP EBITDA (SBC Exp.)"] + [f"${snap['is']['gaap_ebitda'][k]:,.0f}" for k in p_cols],
        ["Memo: Stock-Based Comp (SBC)"] + [f"${snap['is']['sbc'][k]:,.0f}" for k in p_cols],
        ["Memo: Non-GAAP Adj. EBITDA"] + [f"${snap['is']['adj_ebitda'][k]:,.0f}" for k in p_cols],
    ]
    add_styled_table(doc, p_hdrs, is_rows, col_widths=[1.52] + [0.631]*9,
                     bold_rows={0, 3, 10, 17, 19, 20, 22}, total_rows={10, 17, 22}, font_size=7.2,
                     caption="Table 2: Consolidated GAAP Income Statement & Non-GAAP Reconciliation ($M, except Shares & EPS) [ASSUMPTION for FY26E-FY30E]")

    add_chart(doc, "chart_08_gross_and_ebit_margins.png", "Figure 8: Structural Profitability Inflection — Gross Margin, Adjusted EBITDA Margin & GAAP EBIT Margin (FY23A-FY30E).")
    add_chart(doc, "chart_09_opex_operating_leverage.png", "Figure 9: Operating Expense Leverage (% of Revenue) — Over 1,000 bps of Fixed-Cost Scaling (FY23A-FY30E).")
    add_chart(doc, "chart_10_gaap_ebit_to_adj_ebitda_bridge.png", "Figure 10: Explicit GAAP Operating Income to Non-GAAP Adjusted EBITDA Reconciliation Bridge (LTM Q3 2026A).")

    # Balance Sheet & Cash Flow Summary Table
    bscf_rows = [
        ["Operating Cash Flow (CFO)"] + [f"${snap['cf']['cfo'][k]:,.0f}" for k in p_cols],
        ["Capital Expenditures"] + [f"${snap['cf']['capex'][k]:,.0f}" for k in p_cols],
        ["Levered Free Cash Flow (FCF)"] + [f"${snap['cf']['fcf'][k]:,.0f}" for k in p_cols],
        ["Share Repurchases"] + [f"${snap['cf']['buybacks'][k]:,.0f}" for k in p_cols],
        ["Unrestricted Cash & ST Inv."] + [f"${snap['bs']['unrest_cash_sti'][k]:,.0f}" for k in p_cols],
        ["Restricted Cash & Inv. (EXCL.)"] + [f"${snap['bs']['rest_cash_inv'][k]:,.0f}" for k in p_cols],
        ["Total Insurance Reserves"] + [f"${snap['bs']['ins_res'][k]:,.0f}" for k in p_cols],
        ["Non-Operating Equity Inv."] + [f"${snap['bs']['non_op_inv'][k]:,.0f}" for k in p_cols],
        ["Total Gross Debt (Carrying)"] + [f"${snap['bs']['gross_debt'][k]:,.0f}" for k in p_cols],
        ["Total Assets"] + [f"${snap['bs']['total_assets'][k]:,.0f}" for k in p_cols],
        ["Total Liabilities"] + [f"${snap['bs']['total_liab'][k]:,.0f}" for k in p_cols],
        ["Total Uber Stockholders' Equity"] + [f"${snap['bs']['uber_equity'][k]:,.0f}" for k in p_cols],
    ]
    add_styled_table(doc, p_hdrs, bscf_rows, col_widths=[1.52] + [0.631]*9,
                     bold_rows={0, 2, 4, 7, 8, 9, 11}, total_rows={2, 9}, font_size=7.2,
                     caption="Table 3: Cash Flow, Liquidity Segregation & Balance Sheet Summary ($M) — Balance Check = $0.00 Every Period")

    add_chart(doc, "chart_11_fcf_and_conversion.png", "Figure 11: Levered Free Cash Flow ($B) & FCF Margin Expansion (FY23A-FY30E).")
    add_chart(doc, "chart_12_cash_and_insurance_segregation.png", "Figure 12: Balance Sheet Accounting Rigor — Unrestricted Liquidity ($10.07B) vs. Excluded Restricted Insurance Collateral ($11.37B).")
    add_chart(doc, "chart_13_non_op_equity_investments.png", "Figure 13: Itemized Non-Operating Equity Investments Portfolio ($11,473M / $5.44 per Diluted Share as of Q3 2026).")
    add_chart(doc, "chart_14_debt_maturity_and_leverage.png", "Figure 14: Investment-Grade Debt Maturity Profile ($15,787M Principal / $15,664M Carrying Value; Zero 2027 Maturities).")
    add_chart(doc, "chart_15_buybacks_and_share_count.png", "Figure 15: Capital Return Engine — $20B Share Repurchase Program Driving Net Diluted Share Count Reduction.")

    # =========================================================================
    # SECTION 8: SCENARIO ANALYSIS — BEAR / BASE / BULL
    # =========================================================================
    add_sec_heading(doc, "8. Scenario Analysis: Modeling the AV & Margin Spectrum", page_break=True)
    add_p(doc, "To test Uber's valuation resilience across radically different autonomous vehicle and competitive trajectories, our workbook maintains a single dynamic Case selector (Scenarios!C5: 1=Bear, 2=Base, 3=Bull) recalculating all 3 statements and the DCF simultaneously with 0.00 balance checks across all three cases:")

    scen_headers = ["Scenario", "Prob.", "FY25-30E Rev CAGR", "FY30E GAAP EBIT %", "Term. g", "DCF PGR ($/sh)", "Blended Value ($/sh)", "Weighted Contrib."]
    scen_rows = [
        ["Bear Case (AV Disintermediation)", "20%", "5.0%", "9.5%", "2.00%", "$29.65", "$36.28", "$7.26"],
        ["Base Case (Hybrid AV Aggregator)", "60%", "12.1%", "20.4%", "2.75%", "$80.81", "$85.45", "$51.27"],
        ["Bull Case (AV TAM Expansion)", "20%", "17.0%", "25.6%", "3.25%", "$128.36", "$132.88", "$26.58"],
        ["Probability-Weighted Expected Value", "100%", "—", "—", "—", "—", "$85.10", "$85.10"],
    ]
    add_styled_table(doc, scen_headers, scen_rows, col_widths=[1.75, 0.55, 0.90, 0.95, 0.65, 0.80, 0.85, 0.75],
                     total_rows={3}, bold_rows={1, 3}, font_size=7.9,
                     caption="Table 4: Bear / Base / Bull Scenario Matrix & Probability-Weighted Expected Value ($85.10/sh vs. $85.00 Target)")
    add_chart(doc, "chart_16_av_scenario_comparison.png", "Figure 16: Autonomous Vehicle & Operating Scenario Analysis — Implied Share Price & FY2030E GAAP EBIT.")

    # =========================================================================
    # SECTION 9: MULTI-METHODOLOGY VALUATION ANALYSIS (TASK 3)
    # =========================================================================
    add_sec_heading(doc, "9. Multi-Methodology Valuation Analysis", page_break=True)

    # Render core valuation narrative from Task 3 cleanly
    val_sec = parse_md_sections(VAL_MD)
    add_sub_heading(doc, "9.1 Valuation Summary & Blended 12-Month Target Price ($85.00)")
    render_md_section_body(doc, val_sec.get("1. EXECUTIVE VALUATION SUMMARY", []))
    add_chart(doc, "chart_32_valuation_football_field.png", "Figure 17: Uber Technologies Valuation Football Field (Current $66.63 vs. 12M Target $85.00, +27.6% Upside).")

    add_sub_heading(doc, "9.2 Capital Structure, Restricted Cash Exclusion & Enterprise Value Bridge")
    render_md_section_body(doc, val_sec.get("2. CAPITAL STRUCTURE, RESTRICTED CASH EXCLUSION & ENTERPRISE VALUE BRIDGE", []))

    add_sub_heading(doc, "9.3 Discounted Cash Flow (DCF) Valuation, WACC & 5x5 Sensitivities")
    # Explicit WACC Table
    w = snap["wacc"]
    wacc_rows = [
        ["Risk-Free Rate (US 10Y Treasury ^TNX, 2026-11-27)", f"{w['rf']*100:.2f}%", "yfinance ^TNX close 4.936% on 2026-11-27"],
        ["Levered Equity Beta (5Y Monthly Blume-Adjusted)", f"{w['beta']:.2f}x", "Raw 5Y beta 1.28x (yfinance 1.31x) -> Blume 1.20x [ASSUMPTION]"],
        ["Equity Risk Premium (US Implied ERP)", f"{w['erp']*100:.2f}%", "Institutional US ERP benchmark [ASSUMPTION]"],
        ["Cost of Equity (CAPM: Ke = Rf + Beta * ERP)", f"{w['ke']*100:.2f}%", "4.94% + 1.20 * 5.00%"],
        ["Pre-Tax Cost of Debt / Marginal Tax Rate", f"{w['kd_pre']*100:.2f}% / {w['tax']*100:.1f}%", "Rf + 85 bps BBB/Baa1 IG spread; normalized post-VA tax rate"],
        ["After-Tax Cost of Debt (Kd * (1 - T))", f"{w['kd_at']*100:.2f}%", "Tax-effected IG marginal debt cost"],
        ["Capital Weights (Gross Cap: E=$140.5B, D=$15.7B, P=$0)", f"{w['we']*100:.2f}% E / {w['wd']*100:.2f}% D", "Gross-capitalization weights (NCI excluded from WACC)"],
        ["Weighted Average Cost of Capital (WACC)", f"{w['wacc']*100:.2f}%", "Single source linked to DCF!C21 (DCF_WACC)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Basis"], wacc_rows,
                     col_widths=[2.65, 1.35, 3.20], right_cols={1}, bold_rows={3, 5, 7}, total_rows={7}, font_size=8.0,
                     caption="Table 5: 3-Tranche Gross-Capitalization WACC Build (10.29%)")

    # Explicit 5Y UFCF & DCF Bridge Table
    ws_dcf = wb["DCF"]
    ufcf_tbl_rows = [
        ["Revenue ($M)"] + [f"${float(ws_dcf.cell(28, c).value):,.0f}" for c in range(3, 9)],
        ["GAAP EBIT (SBC Strictly Expensed)"] + [f"${float(ws_dcf.cell(29, c).value):,.0f}" for c in range(3, 9)],
        ["Less: Cash Taxes on EBIT (23.5%)"] + [f"${float(ws_dcf.cell(32, c).value):,.0f}" for c in range(3, 9)],
        ["NOPAT"] + [f"${float(ws_dcf.cell(33, c).value):,.0f}" for c in range(3, 9)],
        ["Plus: D&A (IS)"] + [f"${float(ws_dcf.cell(34, c).value):,.0f}" for c in range(3, 9)],
        ["Less: Capital Expenditures"] + [f"${float(ws_dcf.cell(35, c).value):,.0f}" for c in range(3, 9)],
        ["Plus: Operating NWC (excl. Ins. Float)"] + [f"${float(ws_dcf.cell(36, c).value):,.0f}" for c in range(3, 9)],
        ["Unlevered Free Cash Flow (UFCF)"] + [f"${float(ws_dcf.cell(37, c).value):,.0f}" for c in range(3, 9)],
        ["EOY Discount Factor (WACC 10.29%)"] + [f"{float(ws_dcf.cell(41, c).value):.4f}" for c in range(3, 8)] + ["—"],
        ["PV of Explicit UFCF ($M)"] + [f"${float(ws_dcf.cell(42, c).value):,.0f}" for c in range(3, 9)],
    ]
    add_styled_table(doc, ["DCF UFCF Component", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Total"], ufcf_tbl_rows,
                     col_widths=[2.10] + [0.85]*6, bold_rows={1, 3, 7, 9}, total_rows={7, 9}, font_size=7.9,
                     caption="Table 6: 5-Year Unlevered Free Cash Flow Schedule (EOY Discounting, SBC Strictly Expensed) [ASSUMPTION]")

    render_md_section_body(doc, val_sec.get("4. DISCOUNTED CASH FLOW (DCF) VALUATION", []))
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", "Figure 18: 5x5 DCF Sensitivity Heatmap — Implied Share Price Across WACC & Terminal Growth Rate (Base Center = $80.81).")

    add_sub_heading(doc, "9.4 Comparable Company Analysis & Relative Multiples")
    render_md_section_body(doc, val_sec.get("5. COMPARABLE COMPANY ANALYSIS", []))
    add_chart(doc, "chart_24_comps_ev_ebitda_vs_growth.png", "Figure 19: Relative Valuation Scatter — LTM EV / GAAP EBITDA vs. LTM Revenue Growth (UBER vs. 8 Global Peers).")
    add_chart(doc, "chart_25_comps_multiples_comparison.png", "Figure 20: Comparable Multiples Benchmark — Forward P/E & LTM EV/GAAP EBITDA vs. Peer Median.")

    add_sub_heading(doc, "9.5 Pending M&A Strategic Context: Delivery Hero (~EUR 13B) & ezCater ($2.3B)")
    # Pull only the M&A bullets cleanly
    add_p(doc, "While excluded from our standalone base-case financial statements until closing, Uber's two pending acquisitions are pivotal 2027-2028 strategic catalysts. On November 27, 2026, Uber confirmed securing 87.13% of Delivery Hero SE shares under its EUR 41.50/share (~EUR 13B / ~$14.8B) voluntary takeover offer (closing expected 2H 2027 subject to EU/global merger-control approvals and pre-arranged divestiture of 14 overlapping markets to SSW Partners). Combining Delivery Hero's leading positions in MENA (Talabat), APAC (Baemin/Foodpanda), LatAm (PedidosYa), and Europe (Glovo) with Uber Eats creates the undisputed #1 global delivery platform outside China. Separately, Uber's October 5, 2026 agreement to acquire U.S. corporate catering leader ezCater for $2.3 billion in cash adds >140,000 restaurants and >$2.5 billion of high-AOV (>$400) workplace meal bookings directly into Uber for Business and Uber Eats. With $10.4B+ annual FCF, $5.2B in pre-raised Euro Senior Notes, and $11.5B in monetizable non-operating equity stakes (including its existing 24.99% / $3.37B Delivery Hero stake), Uber can fund both transactions while maintaining investment-grade leverage (~2.0x-2.3x pro forma Gross Debt / Combined Adjusted EBITDA [ASSUMPTION]).")

    # =========================================================================
    # SECTION 10: CATALYSTS & RISK ASSESSMENT
    # =========================================================================
    add_sec_heading(doc, "10. Key Catalysts & Comprehensive Risk Assessment", page_break=True)
    render_md_section_body(doc, val_sec.get("7. KEY CATALYSTS & INVESTMENT RISKS", []))
    add_sub_heading(doc, "Detailed 12-Factor Institutional Risk Matrix")
    render_md_section_body(doc, md_sec.get("9. RISK ASSESSMENT", []))

    # =========================================================================
    # APPENDICES: DATA SOURCES & MANDATORY DISCLOSURES
    # =========================================================================
    add_sec_heading(doc, "Appendix A: Data Sources & Primary Filing References", page_break=True)
    render_md_section_body(doc, md_sec.get("10. DATA SOURCES & REFERENCES", []))

    add_sec_heading(doc, "Appendix B: Disclosures & Important Disclaimers")
    add_p(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This document is an internal equity research draft prepared solely for review, verification, and sign-off by [ANALYST NAME — REVIEW REQUIRED]. It has NOT been approved for external distribution, publication, or client dissemination.", bold=True, color=RED_RGB)
    add_p(doc, "NOT INVESTMENT ADVICE: Nothing in this draft constitutes personalized investment advice, an offer to buy or sell any security, or a solicitation of any investment strategy. All forward financial estimates, scenario probabilities, autonomous vehicle adoption curves, WACC assumptions, and valuation multiples are analyst estimates tagged [ASSUMPTION] and are subject to substantial uncertainty and revision.")
    add_p(doc, "GAAP / NON-GAAP SEPARATION & ACCOUNTING BASIS: Historical financial data are extracted directly from Uber Technologies, Inc.'s SEC Form 10-K (FY2024, FY2025) and Form 10-Q (Q3 2026) filings. GAAP Operating Income and DCF Unlevered Free Cash Flow strictly expense Stock-Based Compensation (SBC). Non-GAAP Adjusted EBITDA is presented strictly as a separately reconciled memo metric. Restricted Cash and Restricted Investments ($11,372M as of September 30, 2026) pledged for commercial auto-insurance reserves are strictly excluded from Unrestricted Cash in Net Debt and Enterprise Value calculations.")
    add_p(doc, "RATING SYSTEM DEFINITION: Standardized 12-month expected return thresholds — BUY: >= +15.0%; HOLD: -10.0% to +15.0%; SELL: <= -10.0%. Market prices and comparable peer multiples reflect closing values as of November 27, 2026 via Yahoo Finance (yfinance). Analyst Sign-Off Required: [ANALYST NAME — REVIEW REQUIRED] | Date: 2026-11-30.", size=8.8, color=GREY_RGB)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX report: {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
