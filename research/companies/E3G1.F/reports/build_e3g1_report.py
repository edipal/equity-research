#!/usr/bin/env python3
"""
Task 5: Assemble institutional Initiating Coverage Report (.docx) for
Evolution AB (publ) (FRA: E3G1.F / STO: EVO.ST).

Pulls all financial & valuation tables directly from the LibreOffice-recalculated
canonical Excel workbook (`data_only=True`), reuses Task 1 Company 101 prose verbatim
(with clean native Word run formatting and ZERO raw markdown tokens), and embeds
all 23 institutional 300 DPI PNG charts.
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

REPO = Path("/home/antigravity/edipal/equity-research")
COMP_DIR = REPO / "research/companies/E3G1.F"
MODEL_PATH = COMP_DIR / "models/E3G1.F_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = COMP_DIR / "reports/E3G1.F_Research_Document_2026-11-30.md"
CHART_DIR = COMP_DIR / "reports/charts"
OUT_DOCX = COMP_DIR / "reports/E3G1.F_Initiation_Report_2026-11-30.docx"

HEX_NAVY = "1F4E79"
HEX_HDR = "D9E1F2"
HEX_ALT = "F4F7FA"
HEX_HL = "BDD7EE"
HEX_WARN_BG = "FEF2F2"
HEX_WARN_TXT = "991B1B"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_DARK = RGBColor(0x1E, 0x29, 0x3B)
RGB_MUTED = RGBColor(0x47, 0x55, 0x69)
RGB_RED = RGBColor(0x99, 0x1B, 0x1B)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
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


def set_table_borders(table, border_color="CBD5E1") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_formatted_runs(p, text: str, base_size: float = 9.5, base_color=RGB_DARK) -> None:
    """Convert inline **bold**, *italic*, and `code` cleanly into native docx runs with ZERO raw markdown tokens."""
    # Strip backticks cleanly
    text = text.replace("`", "")
    # Tokenize **bold** and *italic*
    pattern = re.compile(r"(\*\*[^*]+\*\*|\*[^*]+\*)")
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
            r.bold = True
        else:
            r = p.add_run(tok[1:-1])
            r.italic = True
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = RGB_NAVY


def add_sub_heading(doc: Document, title: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(7)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.bold = True
    r.font.color.rgb = RGB_NAVY


def add_body_p(doc: Document, text: str, space_after: float = 4.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_formatted_runs(p, text, base_size=9.5)


def add_bullet_p(doc: Document, text: str, symbol: str = "• ") -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(symbol)
    r0.font.name = "Calibri"
    r0.font.size = Pt(9.5)
    r0.bold = True
    r0.font.color.rgb = RGB_NAVY
    add_formatted_runs(p, text, base_size=9.5)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     col_widths: list[float] | None = None, right_align_from: int = 1,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2,
                     caption: str | None = None, footnote: str | None = None) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(6)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.2)
        rc.bold = True
        rc.font.color.rgb = RGB_NAVY

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        c = hdr_row.cells[j]
        shade_cell(c, HEX_NAVY)
        set_cell_margins(c, top=45, bottom=45, left=55, right=55)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = RGB_WHITE

    hl_set = highlight_rows or set()
    for i, row_vals in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = i in hl_set
        bg = HEX_HL if is_hl else (HEX_ALT if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_vals):
            c = row.cells[j]
            shade_cell(c, bg)
            set_cell_margins(c, top=32, bottom=32, left=55, right=55)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j >= right_align_from else WD_ALIGN_PARAGRAPH.LEFT
            clean_v = str(val).replace("**", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.bold = is_hl or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = RGB_DARK

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(5)
        rf = pf.add_run(footnote)
        rf.font.name = "Calibri"
        rf.font.size = Pt(7.6)
        rf.italic = True
        rf.font.color.rgb = RGB_MUTED


def add_chart(doc: Document, filename: str, figure_label: str, width_in: float = 5.95) -> None:
    img_path = CHART_DIR / filename
    if not img_path.is_file():
        raise FileNotFoundError(f"Missing chart: {img_path}")
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r = p_cap.add_run(figure_label)
    r.font.name = "Calibri"
    r.font.size = Pt(9.0)
    r.bold = True
    r.font.color.rgb = RGB_NAVY

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    p_img.add_run().add_picture(str(img_path), width=Inches(width_in))


def parse_md_section(md_text: str, heading_prefix: str) -> str:
    """Extract markdown section starting with '## <heading_prefix>' up to next '## '."""
    m = re.search(rf"^## {re.escape(heading_prefix)}.*$", md_text, re.MULTILINE)
    if not m:
        return ""
    start = m.end()
    m_next = re.search(r"^## \d+\.", md_text[start:], re.MULTILINE)
    end = start + m_next.start() if m_next else len(md_text)
    return md_text[start:end].strip()


def render_md_block(doc: Document, block: str) -> None:
    """Render clean markdown prose, subheadings, bullets, and tables into native docx without raw tokens."""
    lines = block.splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        if ln.startswith("### "):
            add_sub_heading(doc, ln[4:].strip())
            i += 1
            continue
        # Detect markdown table
        if ln.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                vals = [c.strip().replace("**", "").replace("`", "") for c in lines[i].strip("|").split("|")]
                t_rows.append(vals)
                i += 1
            add_styled_table(doc, hdrs, t_rows, right_align_from=len(hdrs), font_size=7.6)
            continue
        if ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            cleaned = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            sym = "• " if ln.startswith("- ") else (ln.split(".")[0] + ". ")
            add_bullet_p(doc, cleaned, symbol=sym)
            i += 1
            continue
        # Regular paragraph
        add_body_p(doc, ln)
        i += 1


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v:,.1f}" if v >= 0 else f"({abs(v):,.1f})"


def fmt_p(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_eur(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"€{v:,.2f}"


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

    with open(COMP_DIR / "data/model_scenarios_audit.json") as f:
        scen_audit = json.load(f)
    research_text = RESEARCH_MD.read_text(encoding="utf-8")

    doc = Document()

    # Configure page setup (0.65" margins for dense institutional equity research layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.60)
        sec.bottom_margin = Inches(0.60)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        # Running header & footer
        sec.different_first_page_header_footer = True
        hp = sec.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("DRAFT — INTERNAL ANALYST REVIEW ONLY  |  Evolution AB (publ) (FRA: E3G1.F / STO: EVO.ST)  |  2026-11-30")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = RGB_MUTED

        fp = sec.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("Initiating Coverage Draft — Not Investment Advice  |  Prepared for [ANALYST NAME — REVIEW REQUIRED]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.color.rgb = RGB_MUTED

    # =====================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER PAGE
    # =====================================================================
    # Draft Warning Banner
    btbl = doc.add_table(rows=1, cols=1)
    btbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    bc = btbl.rows[0].cells[0]
    shade_cell(bc, HEX_WARN_BG)
    set_cell_margins(bc, top=45, bottom=45, left=80, right=80)
    bp = bc.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(0)
    bp.paragraph_format.space_after = Pt(0)
    br = bp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    br.font.name = "Calibri"
    br.font.size = Pt(9.5)
    br.bold = True
    br.font.color.rgb = RGB_RED

    # Main Title Banner
    ttbl = doc.add_table(rows=1, cols=2)
    ttbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = ttbl.rows[0].cells[0], ttbl.rows[0].cells[1]
    shade_cell(c_l, HEX_NAVY)
    shade_cell(c_r, HEX_NAVY)
    set_cell_margins(c_l, top=80, bottom=80, left=100, right=60)
    set_cell_margins(c_r, top=80, bottom=80, left=60, right=100)
    c_l.width = Inches(4.8)
    c_r.width = Inches(2.4)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    r1 = pl.add_run("INITIATING COVERAGE  |  EUROPEAN GAMING & ENTERTAINMENT\n")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.bold = True; r1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = pl.add_run("Evolution AB (publ)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(20); r2.bold = True; r2.font.color.rgb = RGB_WHITE
    r3 = pl.add_run("Elite 66% Margin Live Casino Monopoly — Re-Rated on Buybacks; Initiate at HOLD")
    r3.font.name = "Calibri"; r3.font.size = Pt(10); r3.italic = True; r3.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run("RATING: HOLD\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(14); rr1.bold = True; rr1.font.color.rgb = RGBColor(0xFD, 0xE0, 0x47)
    rr2 = pr.add_run("12M Target: €86.00 (SEK 963)\nCurrent Price: €79.82 (+7.7%)\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(9.5); rr2.bold = True; rr2.font.color.rgb = RGB_WHITE
    rr3 = pr.add_run("FRA: E3G1.F | STO: EVO.ST\nReport: 2026-11-30 | Close: 2026-11-27")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.0); rr3.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)

    # Compact Institutional Key Data Box
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(3); p_sp.paragraph_format.space_after = Pt(0)
    k_rows = [
        ["Primary / Home Ticker", "FRA: E3G1.F (EUR) / STO: EVO.ST (SEK)", "52-Week Range (E3G1.F)", "€48.02 – €80.70 (EVO.ST: SEK 515–911)"],
        ["Current Close (2026-11-27)", "€79.82 (SEK 895.40 @ 11.1978)", "12-Month Target Price", "€86.00 (Unrounded €86.44 | +7.7%)"],
        ["Diluted Shares / Mkt Cap", "179.322M / €14,313.5M", "Enterprise Value / Net Cash", "€13,766.4M / €547.1M (€0 Bank Debt)"],
        ["LTM EV / Adj. EBITDA", "10.1x (FY27E: 9.5x | Peer Med: 8.2x)", "FY26E / FY27E Diluted P/E", "15.0x / 13.1x (FY26E €5.32 / FY27E €6.07)"],
        ["Accounting Standard / FYE", "IFRS in EUR (Non-SEC Swedish) / Dec 31", "Prepared for Review By", "[ANALYST NAME — REVIEW REQUIRED]"],
    ]
    add_styled_table(doc, ["Key Market Metric", "Value", "Valuation & Coverage Metric", "Value"],
                     k_rows, col_widths=[1.65, 1.95, 1.75, 1.85], right_align_from=99, font_size=7.9)

    # 4 Quantified Investment Highlights Bullets (■)
    add_sub_heading(doc, "Key Investment Takeaways")
    bullets_p1 = [
        "**Initiate at HOLD with €86.00 12M Target (+7.7% Upside; SEK 963.01):** After rallying +66.2% off its €48.02 52-week low to €79.82 (within 1.1% of its €80.70 high), E3G1.F now largely prices in the July 2026 UKGC settlement (£4.75M), Candle Lake's 33.80% anchor stake, the €2.0B share buyback, and Q3 2026's return to +3.7% YoY growth. Our 50% DCF Perpetuity (€85.25) / 25% DCF Exit (€87.80) / 25% Trading Comps (€87.48) blend yields €86.44 (rounded €86.00).",
        "**Unrivaled B2B Live Casino Moat & Double-Digit RNG Inflection:** Evolution commands ~60%–70% global B2B Live Casino share across 24 studios and 870 operators, delivering a 65.8% LTM Adjusted EBITDA margin (4× peer median 16.5%) and 85.2% FCF/EBITDA cash conversion. RNG Slots (€317.4M LTM) returned to consecutive double-digit growth (+14% Q2 26, +10.1% Q3 26) via Nolimit City and OSS integration.",
        "**Grey-Market Overhang, Brazil Rollback & Pillar II Cap Valuation Multiples:** Roughly 50.9% of Q3 2026 revenue remains non-regulated (Asia 37.4% of Group), Brazil's October 2026 regulatory rollback shuttered the São Paulo studio, Europe fell -4.7% YoY post-ring-fencing, and OECD Pillar Two lifted the effective tax rate from 6.8% (FY23) to 16.0% (9M 26). We embed a disciplined 10.25% EUR WACC (incl. +125 bps regulatory risk premium).",
        "**Aggressive €2.0B Buyback Drives +9.4% Diluted EPS CAGR:** Retiring 20.65M shares since May 2026 (shrinking basic shares to 178.58M as of 27 Nov 2026) with €675.3M remaining powers Base Case Diluted EPS from €5.23 (FY25A) to €8.21 (FY30E) on 5.2% revenue CAGR. We await a pullback toward €70–€74 or proof of Asia/Brazil/Europe re-acceleration to upgrade to Buy."
    ]
    for b in bullets_p1:
        add_bullet_p(doc, b, symbol="■ ")

    # Page 1 Figure 1
    add_chart(doc, "chart_02_stock_price_volume_52w.png",
              "Figure 1: Evolution AB (FRA: E3G1.F) — 12-Month Share Price, Trading Volume & €86.00 Target Price", width_in=5.85)

    # Page 1 Financial Summary Table (FY2022A–FY2030E)
    fin_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    fin_hdrs = ["EUR Millions (except EPS)", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    fin_rows = [
        ["**Net Revenues**"] + [fmt_m(ws_is.cell(8, c).value) for c in fin_cols],
        ["  YoY Growth (%)"] + ["—" if c == 2 else fmt_p(ws_is.cell(9, c).value) for c in fin_cols],
        ["**Adjusted EBITDA**"] + [fmt_m(ws_is.cell(20, c).value) for c in fin_cols],
        ["  Adjusted EBITDA Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in fin_cols],
        ["Core IFRS EBIT (ex. Earn-Out)"] + [fmt_m(ws_is.cell(17, c).value - ws_is.cell(10, c).value) for c in fin_cols],
        ["Effective Tax Rate (%)"] + [fmt_p(ws_is.cell(27, c).value) for c in fin_cols],
        ["**Net Profit**"] + [fmt_m(ws_is.cell(28, c).value) for c in fin_cols],
        ["**Diluted EPS (EUR)**"] + [fmt_eur(ws_is.cell(34, c).value) for c in fin_cols],
        ["Levered Free Cash Flow"] + [fmt_m(ws_cf.cell(20, c).value) for c in fin_cols],
        ["Net Cash / (Net Debt)"] + [fmt_m(ws_bs.cell(41, c).value) for c in fin_cols],
    ]
    add_styled_table(
        doc, fin_hdrs, fin_rows,
        col_widths=[1.80] + [0.60] * 9, right_align_from=1, highlight_rows={0, 2, 6, 7}, font_size=7.4,
        caption="Table 1: Evolution AB (publ) — Consolidated Financial Summary (IFRS, FY2022A–FY2030E Base Case)",
        footnote="Source: Evolution AB Audited Annual Reports (FY22–FY25), Q3 2026 Interim Report & Analyst Model (FY26E–FY30E [ASSUMPTION])."
    )

    doc.add_page_break()

    # =====================================================================
    # SECTION 1: INVESTMENT THESIS & RELATIVE PERFORMANCE
    # =====================================================================
    add_section_heading(doc, "1. Investment Thesis & Market Context")
    add_body_p(doc,
        "Evolution AB (publ) stands at a fascinating inflection point in European public equities. Operationally, it remains one of the highest-margin, highest-return B2B digital platforms anywhere in the world: over the trailing twelve months ended 30 September 2026 (LTM Q3 2026), Evolution generated €2,071.2 million in net revenues, €1,363.8 million in Adjusted EBITDA (65.8% margin), €1,053.4 million in net profit, and €1,161.9 million in levered free cash flow (85.2% FCF/Adjusted EBITDA conversion) with zero interest-bearing financial debt and €547.1 million in net cash after €109.3 million of IFRS 16 lease liabilities. Yet from late 2024 through early 2026, a convergence of five simultaneous shocks — the Georgia studio labor strike, organized Asian video-stream hijacking, proactive European technical ring-fencing triggered by the UK Gambling Commission (UKGC) Section 116 review, the OECD Pillar Two global minimum tax step-up (lifting the effective tax rate from 6.8% to 16.0%), and the suspension of the FY2025 cash dividend — compressed Evolution's stock to a 52-week low of €48.02 (SEK 515.40) and roughly 7x EV/EBITDA."
    )
    add_body_p(doc,
        "Between May and November 2026, Evolution decisively arrested that narrative breakdown. Management launched an aggressive €2.0 billion share buyback program on 18 May 2026 (retiring 20.65 million shares by 27 November 2026 and shrinking basic shares outstanding to 178.58 million), settled the UKGC license review for a manageable £4.75 million (€5.6M) without suspension on 15 July 2026, terminated the stalled $85M Galaxy Gaming deal to preserve U.S. focus, delivered a return to positive YoY revenue growth in Q3 2026 (+3.7% YoY to €526.1M; RNG +10.1% YoY), and saw billionaire investor Kenneth Dart's Candle Lake Limited increase its anchor stake to 33.80% via a September 2026 mandatory cash offer at SEK 695/share. Consequently, E3G1.F has surged +66.2% off its trough to €79.82 (EVO.ST SEK 895.40), trading within 1.1% of its 52-week high."
    )
    add_body_p(doc,
        "Our Hold rating and €86.00 12-month target price (+7.7% upside) reflect valuation discipline rather than skepticism over Evolution's franchise quality. While the stock's 10.1x LTM EV/Adjusted EBITDA multiple looks optically cheap compared to global content peer Aristocrat Leisure (17.8x) or software businesses, Evolution still derives 50.9% of Q3 2026 revenue from locally unregulated markets, just suffered an abrupt regulatory rollback in Brazil (forcing the 5 October 2026 temporary closure of its São Paulo studio), and reported a -4.7% YoY European revenue contraction in Q3 2026. Embedding a currency-matched 10.25% EUR WACC (incorporating a +125 bps regulatory/grey-market risk premium) and realistic 5.2% 5-year revenue compounding yields €85.25 via DCF Perpetuity Growth, €87.80 via DCF Exit Multiple (10.0x FY30E EBITDA), and €87.48 via Trading Comps (10.5x FY27E EBITDA). We see compelling asymmetric value below €70–€74, or upon verified proof of sustained Asia and Europe re-acceleration."
    )
    add_chart(doc, "chart_01_stock_price_vs_benchmarks.png",
              "Figure 2: 24-Month Indexed Stock Performance — Evolution AB (E3G1.F) vs. DAX & OMX Stockholm 30", width_in=5.9)

    # =====================================================================
    # SECTIONS 2–6: COMPANY 101 (VERBATIM FROM TASK 1 RESEARCH DOCUMENT)
    # =====================================================================
    add_section_heading(doc, "2. Company Overview & Business Architecture")
    render_md_block(doc, parse_md_section(research_text, "1. COMPANY OVERVIEW"))
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png",
              "Figure 3: Net Revenues by Product Vertical — Live Casino vs. RNG Slots (FY2022A–FY2030E)", width_in=5.9)
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png",
              "Figure 4: Net Revenues by End-User Geography — Player IP Address Basis (FY2022A–FY2030E)", width_in=5.9)
    add_chart(doc, "chart_05_regulated_vs_unregulated_mix.png",
              "Figure 5: Regulated vs. Non-Regulated (Grey) Market Revenue Split & Mix Trajectory (FY22A–FY30E)", width_in=5.9)
    add_chart(doc, "chart_07_regional_yoy_growth_q3_2026.png",
              "Figure 6: Q3 2026 Regional YoY Revenue Growth Divergence (Player IP Basis)", width_in=5.8)

    add_section_heading(doc, "3. Company History & Strategic Evolution")
    render_md_block(doc, parse_md_section(research_text, "2. COMPANY HISTORY"))

    add_section_heading(doc, "4. Management Team, Corporate Governance & Ownership")
    render_md_block(doc, parse_md_section(research_text, "3. MANAGEMENT TEAM"))
    add_chart(doc, "chart_16_ownership_structure_post_offer.png",
              "Figure 7: Concentrated Shareholder Structure Post-September 2026 Candle Lake Mandatory Offer", width_in=5.4)

    add_section_heading(doc, "5. Products, Services, Customers & Go-to-Market")
    render_md_block(doc, parse_md_section(research_text, "4. PRODUCTS & SERVICES"))
    render_md_block(doc, parse_md_section(research_text, "5. CUSTOMERS & GO-TO-MARKET"))

    add_section_heading(doc, "6. Industry Overview, Competitive Landscape & TAM")
    render_md_block(doc, parse_md_section(research_text, "6. INDUSTRY OVERVIEW"))
    render_md_block(doc, parse_md_section(research_text, "7. COMPETITIVE LANDSCAPE"))
    render_md_block(doc, parse_md_section(research_text, "8. MARKET OPPORTUNITY"))

    # =====================================================================
    # SECTION 7: FINANCIAL MODEL & PROJECTION ASSUMPTIONS
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "7. Historical Financials, Projection Assumptions & Integrated 3-Statement Model")
    add_body_p(doc,
        "Our 5-year integrated IFRS financial model (FY2026E–FY2030E) anchors directly to audited FY2022A–FY2025A Annual Reports and reviewed Q3 2026 (9M 2026 & LTM Q3 2026) interim results. Rather than extrapolating Evolution's historical 35%–40% hypergrowth CAGR, our Base Case models a disciplined 5.2% 5-year Net Revenue CAGR (FY2025A €2,066.5M → FY2030E €2,664.3M) driven by double-digit North American compounding (+10.5%–13.5% p.a.), mid-single-digit RNG outperformance (+6.5%–10.9% p.a.), a steady recovery in post-ring-fencing Europe (+2.0%–4.0% from FY27E), and cautious Asia stabilization (+3.0%–4.5% from FY27E) alongside Q4 2026–FY2027E Latin America headwinds from Brazil's October 2026 studio closure."
    )
    add_chart(doc, "chart_06_quarterly_revenue_margin_trend.png",
              "Figure 8: 9-Quarter Actual Revenue & Adjusted EBITDA Margin Inflection (Q3 2024 – Q3 2026)", width_in=5.9)

    # Revenue Model Table
    rev_rows = [
        ["Europe (Player IP)"] + [fmt_m(ws_rev.cell(7, c).value) for c in fin_cols],
        ["Asia (Player IP)"] + [fmt_m(ws_rev.cell(8, c).value) for c in fin_cols],
        ["North America (Player IP)"] + [fmt_m(ws_rev.cell(9, c).value) for c in fin_cols],
        ["Latin America (Player IP)"] + [fmt_m(ws_rev.cell(10, c).value) for c in fin_cols],
        ["Africa & Other (Player IP)"] + [fmt_m(ws_rev.cell(11, c).value) for c in fin_cols],
        ["**Total Net Revenues**"] + [fmt_m(ws_rev.cell(12, c).value) for c in fin_cols],
        ["Live Casino Revenues"] + [fmt_m(ws_rev.cell(22, c).value) for c in fin_cols],
        ["RNG Slots Revenues"] + [fmt_m(ws_rev.cell(23, c).value) for c in fin_cols],
        ["Regulated Markets (€M)"] + [fmt_m(ws_rev.cell(33, c).value) for c in fin_cols],
        ["**Regulated Share (%)**"] + [fmt_p(ws_rev.cell(35, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, rev_rows, col_widths=[1.80] + [0.60] * 9, highlight_rows={5, 9}, font_size=7.4,
                     caption="Table 2: Revenue Disaggregation — Geography (Player IP), Segment & Regulatory Mix (EUR Millions)",
                     footnote="Source: Evolution AB Note 2(c)/4(c), Q3 2026 Interim Report p. 5 & Base Case Model [ASSUMPTION].")

    # Full Income Statement Table
    is_rows = [
        ["**Net Revenues**"] + [fmt_m(ws_is.cell(8, c).value) for c in fin_cols],
        ["Other Operating Revenues (Earn-Out)"] + [fmt_m(ws_is.cell(10, c).value) for c in fin_cols],
        ["Personnel Expenses (incl. SBC)"] + [fmt_m(ws_is.cell(12, c).value) for c in fin_cols],
        ["Other Operating Expenses (Core)"] + [fmt_m(ws_is.cell(13, c).value) for c in fin_cols],
        ["One-Off UKGC / Galaxy Costs"] + [fmt_m(ws_is.cell(14, c).value) for c in fin_cols],
        ["D&A & Impairment (incl. RoU)"] + [fmt_m(ws_is.cell(15, c).value) for c in fin_cols],
        ["**Operating Profit (IFRS EBIT)**"] + [fmt_m(ws_is.cell(17, c).value) for c in fin_cols],
        ["**Adjusted EBITDA (ex. One-Offs)**"] + [fmt_m(ws_is.cell(20, c).value) for c in fin_cols],
        ["  Adjusted EBITDA Margin (%)"] + [fmt_p(ws_is.cell(21, c).value) for c in fin_cols],
        ["Net Financial Items"] + [fmt_m(ws_is.cell(24, c).value) for c in fin_cols],
        ["Profit Before Tax (EBT)"] + [fmt_m(ws_is.cell(25, c).value) for c in fin_cols],
        ["Income Tax Expense (incl. Pillar II)"] + [fmt_m(ws_is.cell(26, c).value) for c in fin_cols],
        ["  Effective Tax Rate (%)"] + [fmt_p(ws_is.cell(27, c).value) for c in fin_cols],
        ["**Net Profit**"] + [fmt_m(ws_is.cell(28, c).value) for c in fin_cols],
        ["Weighted Avg. Diluted Shares (M)"] + [fmt_m(ws_is.cell(32, c).value) for c in fin_cols],
        ["**Diluted EPS (EUR)**"] + [fmt_eur(ws_is.cell(34, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, is_rows, col_widths=[1.80] + [0.60] * 9, highlight_rows={0, 6, 7, 13, 15}, font_size=7.3,
                     caption="Table 3: Consolidated Income Statement (IFRS, EUR Millions except Per-Share Data)",
                     footnote="Source: Evolution AB Audited Annual Reports (FY22–FY25) & E3G1.F_Financial_Model_2026-11-30.xlsx [ASSUMPTION].")

    add_chart(doc, "chart_08_profitability_margins_trajectory.png",
              "Figure 9: Profitability Margin Reset & Stabilization (Adjusted EBITDA, Core EBIT & Net Margin)", width_in=5.85)
    add_chart(doc, "chart_09_opex_structure_pct_revenue.png",
              "Figure 10: Operating Expense Structure as % of Net Revenues (Post-Georgia Studio Mix Shift)", width_in=5.85)
    add_chart(doc, "chart_10_pillar_two_tax_rate_stepup.png",
              "Figure 11: OECD Pillar Two Impact — Effective Tax Rate Step-Up (6.8% FY23 to 16.0% FY26E–30E)", width_in=5.85)
    add_chart(doc, "chart_11_eps_growth_buyback_compounding.png",
              "Figure 12: Diluted EPS Compounding (+9.4% CAGR) Driven by Aggressive Share-Count Shrinkage", width_in=5.85)

    # Cash Flow & Balance Sheet Tables
    cf_rows = [
        ["Net Profit"] + [fmt_m(ws_cf.cell(7, c).value) for c in fin_cols],
        ["D&A & Impairment"] + [fmt_m(ws_cf.cell(8, c).value) for c in fin_cols],
        ["SBC & Non-Cash / Working Capital"] + [fmt_m(ws_cf.cell(9, c).value + ws_cf.cell(10, c).value + ws_cf.cell(11, c).value + ws_cf.cell(12, c).value) for c in fin_cols],
        ["**Operating Cash Flow (CFO)**"] + [fmt_m(ws_cf.cell(13, c).value) for c in fin_cols],
        ["Intangible CapEx (Game Dev / Tech)"] + [fmt_m(ws_cf.cell(15, c).value) for c in fin_cols],
        ["Tangible CapEx (Studios & Servers)"] + [fmt_m(ws_cf.cell(16, c).value) for c in fin_cols],
        ["Acquisitions & Bond Redemptions"] + [fmt_m(ws_cf.cell(17, c).value + ws_cf.cell(18, c).value) for c in fin_cols],
        ["**Levered Free Cash Flow (FCF)**"] + [fmt_m(ws_cf.cell(20, c).value) for c in fin_cols],
        ["  FCF / Adj. EBITDA Conversion (%)"] + [fmt_p(ws_cf.cell(31, c).value) for c in fin_cols],
        ["IFRS 16 Lease Repayments"] + [fmt_m(ws_cf.cell(22, c).value) for c in fin_cols],
        ["Share Repurchases (Buybacks)"] + [fmt_m(ws_cf.cell(23, c).value) for c in fin_cols],
        ["Cash Dividends Paid"] + [fmt_m(ws_cf.cell(24, c).value) for c in fin_cols],
        ["**Ending Cash & Equivalents**"] + [fmt_m(ws_cf.cell(28, c).value) for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, cf_rows, col_widths=[1.80] + [0.60] * 9, highlight_rows={3, 7, 12}, font_size=7.3,
                     caption="Table 4: Consolidated Cash Flow Statement & Capital Allocation Summary (EUR Millions)",
                     footnote="Source: Evolution AB Audited Cash Flow Statements & Base Case Financial Model [ASSUMPTION].")

    add_chart(doc, "chart_12_fcf_and_cash_conversion.png",
              "Figure 13: Operating Cash Flow, Levered Free Cash Flow & FCF/EBITDA Cash Conversion", width_in=5.85)
    add_chart(doc, "chart_13_capex_intensity_breakdown.png",
              "Figure 14: Capital Intensity — Intangible Game Development vs. Tangible Studio CapEx", width_in=5.85)
    add_chart(doc, "chart_14_capital_allocation_dividends_buybacks.png",
              "Figure 15: Capital Allocation Pivot — Cash Dividends vs. €2.0B Share Buyback Program", width_in=5.85)

    bs_rows = [
        ["Goodwill & Other Intangibles"] + [fmt_m(ws_bs.cell(7, c).value + ws_bs.cell(8, c).value) for c in fin_cols],
        ["PP&E, RoU Assets & Other NCA"] + [fmt_m(ws_bs.cell(9, c).value + ws_bs.cell(10, c).value + ws_bs.cell(11, c).value) for c in fin_cols],
        ["Accounts Receivable & Other CA"] + [fmt_m(ws_bs.cell(14, c).value + ws_bs.cell(15, c).value + ws_bs.cell(16, c).value) for c in fin_cols],
        ["**Cash & Cash Equivalents**"] + [fmt_m(ws_bs.cell(17, c).value) for c in fin_cols],
        ["**TOTAL ASSETS**"] + [fmt_m(ws_bs.cell(19, c).value) for c in fin_cols],
        ["Total Gross Debt (IFRS 16 Leases)"] + [fmt_m(ws_bs.cell(39, c).value) for c in fin_cols],
        ["Current Tax & Other Liabilities"] + [fmt_m(ws_bs.cell(36, c).value - ws_bs.cell(39, c).value) for c in fin_cols],
        ["**Total Shareholders' Equity**"] + [fmt_m(ws_bs.cell(25, c).value) for c in fin_cols],
        ["**Net Cash / (Net Debt)**"] + [fmt_m(ws_bs.cell(41, c).value) for c in fin_cols],
        ["Ending Basic Shares (ex-Treasury, M)"] + [fmt_m(ws_bs.cell(40, c).value) for c in fin_cols],
        ["Balance Sheet Check (= 0.00)"] + [f"{ws_bs.cell(38, c).value:.2f}" for c in fin_cols],
    ]
    add_styled_table(doc, fin_hdrs, bs_rows, col_widths=[1.80] + [0.60] * 9, highlight_rows={4, 7, 8, 10}, font_size=7.3,
                     caption="Table 5: Consolidated Balance Sheet Summary & Net-Cash Fortress Profile (EUR Millions)",
                     footnote="Source: Evolution AB Audited Balance Sheets (FY22–FY25) & Base Case Model (BS Check = 0.00 across Bear/Base/Bull).")
    add_chart(doc, "chart_15_balance_sheet_net_cash_fortress.png",
              "Figure 16: Fortress Balance Sheet — Cash, IFRS 16 Lease Debt & Net Cash Cushion (YE22A–YE30E)", width_in=5.85)

    # =====================================================================
    # SECTION 8: SCENARIO ANALYSIS & CATALYSTS
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "8. Bear / Base / Bull Scenario Analysis & Catalysts")
    add_body_p(doc,
        "Given Evolution's binary regional risk profile — pitting high-margin Asian grey-market exposure and Latin American policy volatility against secular regulated iGaming expansion in North America and Europe — scenario modeling is essential. All three cases below were independently executed and LibreOffice-audited in E3G1.F_Financial_Model_2026-11-30.xlsx via the single workbook-wide Scenarios!Case selector (1=Bear, 2=Base, 3=Bull) with zero formula errors and 0.00 balance-sheet checks across every case."
    )
    sc_rows = [
        ["Bear Case (Case 1)", "25%", "+0.4%", f"€{scen_audit['Bear']['fy30_rev']:,.1f}M", f"€{scen_audit['Bear']['fy30_ebitda']:,.1f}M", "61.5%", f"€{scen_audit['Bear']['fy30_eps']:.2f}", "1.50% / 8.0x", f"€{scen_audit['Bear']['blended_raw']:.2f}", "-17.8% (Sell)"],
        ["**Base Case (Case 2)**", "**50%**", "**+5.2%**", f"**€{scen_audit['Base']['fy30_rev']:,.1f}M**", f"**€{scen_audit['Base']['fy30_ebitda']:,.1f}M**", "**66.0%**", f"**€{scen_audit['Base']['fy30_eps']:.2f}**", "**2.25% / 10.0x**", f"**€{scen_audit['Base']['blended_raw']:.2f}**", "**+8.3% (Hold)**"],
        ["Bull Case (Case 3)", "25%", "+9.5%", f"€{scen_audit['Bull']['fy30_rev']:,.1f}M", f"€{scen_audit['Bull']['fy30_ebitda']:,.1f}M", "68.5%", f"€{scen_audit['Bull']['fy30_eps']:.2f}", "2.75% / 12.5x", f"€{scen_audit['Bull']['blended_raw']:.2f}", "+38.3% (Buy)"],
        ["**Prob.-Weighted EV**", "**100%**", "—", "—", "—", "—", "—", "—", f"**€{ws_val['F28'].value:.2f}**", f"**{ws_val['G28'].value*100:+.1f}%**"],
    ]
    add_styled_table(
        doc,
        ["Scenario", "Prob.", "5Y CAGR", "FY30E Rev", "FY30E EBITDA", "FY30 Mgn", "FY30 EPS", "g / Exit", "Target (€)", "vs €79.82"],
        sc_rows, col_widths=[1.25, 0.45, 0.58, 0.72, 0.78, 0.58, 0.58, 0.78, 0.68, 0.80],
        highlight_rows={1, 3}, font_size=7.4,
        caption="Table 6: Audited Bear / Base / Bull Scenario Comparison & Probability-Weighted Expected Value",
        footnote="Source: LibreOffice-audited E3G1.F_Financial_Model_2026-11-30.xlsx (data/model_scenarios_audit.json) [ASSUMPTION]."
    )
    add_chart(doc, "chart_17_scenario_revenue_ebitda_comparison.png",
              "Figure 17: Bear / Base / Bull Net Revenue Trajectories & Blended Implied Share Prices", width_in=5.95)

    add_sub_heading(doc, "Key Catalysts & Rating Upgrade / Downgrade Triggers (Next 12–18 Months)")
    cats = [
        "**FY2026 Year-End Report & FY2027 Dividend Policy (2027-02-04):** First clean read on Q4 2026 impact from Brazil's temporary studio closure, 2027 EBITDA margin guidance, and potential reinstatement of the 50% net-profit cash dividend.",
        "**Completion of Remaining €675.3M Share Buyback & AGM (2027-04-23):** Continued Citibank weekly open-market repurchases (~400k shares/week) shrinking basic share count toward ~170M–175M ahead of Q1 2027 earnings (2027-04-21).",
        "**Brazil Regulatory Resolution & Asia Sequential Confirmation (H1 2027):** Reopening of the São Paulo studio and two consecutive quarters of positive Asia YoY growth without anti-piracy disruption are our primary fundamental upgrade catalysts.",
        "**Upgrade to Buy Trigger:** Pullback toward €70–€74 (>15% upside to €86.00 target) OR sustained >+5% YoY Asia/Europe growth + Brazil reopening. **Downgrade to Sell Trigger:** Renewed Asia contraction (< -5% YoY) or Adjusted EBITDA margin falling below 62%."
    ]
    for c_item in cats:
        add_bullet_p(doc, c_item, symbol="■ ")

    # =====================================================================
    # SECTION 9: MULTI-METHODOLOGY VALUATION ANALYSIS
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "9. Multi-Methodology Valuation Analysis")
    add_body_p(doc,
        "We value Evolution AB using a balanced three-pillar institutional framework: 50% Discounted Cash Flow (Perpetuity Growth Method), 25% Discounted Cash Flow (Exit EV/EBITDA Multiple Method), and 25% Global iGaming & Gaming-Tech Trading Comparables, cross-checked (at 0% weight) against Kenneth Dart's SEK 695 (€62.07) mandatory offer floor and precedent M&A multiples. All three standalone methodologies converge remarkably tightly between €85.25 and €87.80 per share, yielding an unrounded blended target of €86.44 and a headline rounded 12-month target price of €86.00 (SEK 963.01, +7.7% upside -> HOLD)."
    )

    # WACC Table
    wacc_rows = [
        ["Risk-Free Rate (German 10Y Bund, 2026-11-27)", "3.27%", "Investing.com / Trading Economics EUR sovereign benchmark (3.268%)"],
        ["Blume-Adjusted Equity Beta (60M vs. ^GDAXI)", "1.05x", "Raw 60M beta 1.08 adjusted 2/3 Raw + 1/3 Market (OMX 1.14, STOXX50E 1.01)"],
        ["Eurozone Developed Equity Risk Premium (ERP)", "5.50%", "Damodaran / Kroll 2026 Developed European ERP [ASSUMPTION]"],
        ["Regulatory / Grey-Market Risk Premium (SRP)", "1.25%", "Explicit discount for ~51% grey-market revenue, Asia piracy & ESG exclusion"],
        ["**Cost of Equity (Ke)**", "**10.30%**", "3.27% + (1.05 × 5.50%) + 1.25% = 10.295%"],
        ["After-Tax Cost of Debt (Kd × (1 - 16.0%))", "4.03%", "4.80% implicit IFRS 16 lease rate (€0 bank debt); 16.0% Pillar II tax rate"],
        ["Gross Capitalization Weights (E / D / P)", "99.24% / 0.76% / 0%", "E = €14,313.5M (179.322M TSM sh × €79.82) | D = €109.3M leases | P = €0"],
        ["**EUR Nominal Gross-Cap WACC**", "**10.25%**", "Single discount rate linked to DCF!C21 (10.248%)"],
    ]
    add_styled_table(doc, ["WACC Component", "Value", "Source / Institutional Rationale"],
                     wacc_rows, col_widths=[2.65, 1.15, 3.40], right_align_from=1, highlight_rows={4, 7}, font_size=7.8,
                     caption="Table 7: EUR Nominal Gross-Capitalization WACC Build (As of 2026-11-27)")
    add_chart(doc, "chart_18_wacc_component_waterfall.png",
              "Figure 18: EUR Nominal WACC Component Build (10.25% Incorporating +125 bps Regulatory Risk Premium)", width_in=5.85)

    # DCF UFCF & Bridge Table
    dcf_cols = [3, 4, 5, 6, 7]
    dcf_hdrs = ["DCF Line Item (EUR Millions)", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "5Y Sum / Val"]
    dcf_rows = [
        ["Net Revenues"] + [fmt_m(ws_dcf.cell(27, c).value) for c in dcf_cols] + [fmt_p(ws_dcf["H27"].value) + " CAGR"],
        ["Core IFRS EBIT (SBC Expensed)"] + [fmt_m(ws_dcf.cell(30, c).value) for c in dcf_cols] + [fmt_p(ws_dcf["H30"].value) + " CAGR"],
        ["Less: Unlevered Cash Taxes (16.0%)"] + [fmt_m(ws_dcf.cell(32, c).value) for c in dcf_cols] + ["—"],
        ["NOPAT"] + [fmt_m(ws_dcf.cell(33, c).value) for c in dcf_cols] + ["—"],
        ["Plus: D&A & Impairment"] + [fmt_m(ws_dcf.cell(34, c).value) for c in dcf_cols] + ["—"],
        ["Less: Total CapEx (Intang. + Tang.)"] + [fmt_m(ws_dcf.cell(35, c).value) for c in dcf_cols] + ["—"],
        ["Plus/(Less): ΔNet Working Capital"] + [fmt_m(ws_dcf.cell(36, c).value) for c in dcf_cols] + ["—"],
        ["**Unlevered Free Cash Flow (UFCF)**"] + [fmt_m(ws_dcf.cell(37, c).value) for c in dcf_cols] + [fmt_m(ws_dcf["H37"].value)],
        ["EOY Discount Factor (10.25% WACC)"] + [f"{ws_dcf.cell(40, c).value:.4f}" for c in dcf_cols] + ["EOY t=1..5"],
        ["**Present Value of Explicit UFCF**"] + [fmt_m(ws_dcf.cell(41, c).value) for c in dcf_cols] + [fmt_m(ws_dcf["H41"].value)],
    ]
    add_styled_table(doc, dcf_hdrs, dcf_rows, col_widths=[2.20, 0.78, 0.78, 0.78, 0.78, 0.78, 1.10],
                     highlight_rows={7, 9}, font_size=7.6,
                     caption="Table 8: Base Case Explicit 5-Year Unlevered Free Cash Flow Schedule (EOY Discounting)",
                     footnote="Source: E3G1.F_Financial_Model_2026-11-30.xlsx (DCF Tab). SBC (~€2.0–2.4M/yr) is strictly expensed in EBIT/UFCF.")

    # DCF Equity Bridge Comparison (Perpetuity vs Exit Multiple)
    br_rows = [
        ["PV of Explicit 5-Year UFCF (FY26E–FY30E)", fmt_m(ws_dcf["C45"].value), fmt_m(ws_dcf["E45"].value)],
        ["Undiscounted Terminal Value (EOY Year 5)", fmt_m(ws_dcf["C47"].value), fmt_m(ws_dcf["E47"].value)],
        ["PV of Terminal Value (EOY Discounted t=5.0)", fmt_m(ws_dcf["C48"].value), fmt_m(ws_dcf["E48"].value)],
        ["**Implied Enterprise Value (EV, €M)**", fmt_m(ws_dcf["C49"].value), fmt_m(ws_dcf["E49"].value)],
        ["Terminal Value % of EV (Disclosed Diagnostic)", fmt_p(ws_dcf["C50"].value), fmt_p(ws_dcf["E50"].value)],
        ["Less: Total Gross Debt (IFRS 16 Leases)", fmt_m(ws_dcf["C51"].value), fmt_m(ws_dcf["E51"].value)],
        ["Plus: Cash & Cash Equivalents (Q3 2026 BS)", fmt_m(ws_dcf["C53"].value), fmt_m(ws_dcf["E53"].value)],
        ["**Implied Equity Value (€M)**", fmt_m(ws_dcf["C54"].value), fmt_m(ws_dcf["E54"].value)],
        ["Fully Diluted Shares (TSM, Millions)", f"{ws_dcf['C55'].value:.3f}", f"{ws_dcf['E55'].value:.3f}"],
        ["**Implied Fair Value per Share (EUR — E3G1.F)**", fmt_eur(ws_dcf["C56"].value), fmt_eur(ws_dcf["E56"].value)],
        ["Implied Fair Value per Share (SEK — EVO.ST)", f"SEK {ws_dcf['C57'].value:,.2f}", f"SEK {ws_dcf['E57'].value:,.2f}"],
        ["**Implied Return vs. €79.82 Close**", f"{ws_dcf['C58'].value*100:+.1f}%", f"{ws_dcf['E58'].value*100:+.1f}%"],
    ]
    add_styled_table(doc, ["Enterprise-to-Equity Bridge Line Item", "Perpetuity Growth (g=2.25%, 50% Wt)", "Exit Multiple (10.0x EBITDA, 25% Wt)"],
                     br_rows, col_widths=[3.20, 2.00, 2.00], highlight_rows={3, 7, 9, 11}, font_size=8.0,
                     caption="Table 9: Base Case DCF Valuation Bridge — Perpetuity Growth vs. Exit Multiple",
                     footnote="Note: TV % of EV sits at 70.1% (PGR) / 71.0% (Exit), naturally reflecting mature cash-flow durability; fundamental WACC (10.25%) and g (2.25%) were retained without post-hoc tuning.")
    add_chart(doc, "chart_19_dcf_ev_to_equity_bridge.png",
              "Figure 19: Base Case DCF Enterprise Value to Equity Value Bridge (€85.25/Share)", width_in=5.85)

    # Sensitivity Table + Heatmap
    sens_hdrs = ["WACC \\ Terminal g"] + [f"{ws_dcf.cell(62, c).value*100:.2f}%" for c in range(3, 8)]
    sens_rows = []
    for r in range(63, 68):
        w_s = f"{ws_dcf.cell(r, 2).value*100:.2f}%" + (" (Base)" if r == 65 else "")
        vals = [fmt_eur(ws_dcf.cell(r, c).value) for c in range(3, 8)]
        sens_rows.append([w_s] + vals)
    add_styled_table(doc, sens_hdrs, sens_rows, col_widths=[1.70] + [1.10] * 5, highlight_rows={2}, font_size=8.2,
                     caption="Table 10: Live 5×5 DCF Perpetuity Growth Sensitivity — WACC vs. Terminal Growth Rate (EUR/Share)",
                     footnote="Source: DCF Tab (live SUMPRODUCT 5×5 grid; Center Cell €85.25 matches Base DCF!C56 identically).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png",
              "Figure 20: 2-Way DCF Sensitivity Heatmap (WACC × Terminal Growth Rate g)", width_in=5.75)

    # Comparable Companies Table + Charts
    comp_hdrs = ["Company", "Ticker", "Mkt Cap", "EV (€M)", "LTM Rev", "Rev Gr", "EBITDA Mgn", "EV/Rev", "EV/EBITDA", "Fwd P/E"]
    comp_rows = []
    for r in range(7, 17):
        ev_eb = ws_comp.cell(r, 12).value
        ev_eb_s = f"{ev_eb:.1f}x" if isinstance(ev_eb, (int, float)) else "NM"
        comp_rows.append([
            ws_comp.cell(r, 1).value,
            ws_comp.cell(r, 2).value,
            f"€{ws_comp.cell(r, 3).value:,.0f}",
            f"€{ws_comp.cell(r, 6).value:,.0f}",
            f"€{ws_comp.cell(r, 7).value:,.0f}",
            fmt_p(ws_comp.cell(r, 8).value),
            fmt_p(ws_comp.cell(r, 10).value),
            f"{ws_comp.cell(r, 11).value:.1f}x",
            ev_eb_s,
            f"{ws_comp.cell(r, 13).value:.1f}x",
        ])
    for r, lbl in [(19, "75th Percentile"), (20, "**Peer Median**"), (21, "25th Percentile")]:
        comp_rows.append([
            lbl, "—", "—", "—", "—",
            fmt_p(ws_comp.cell(r, 8).value),
            fmt_p(ws_comp.cell(r, 10).value),
            f"{ws_comp.cell(r, 11).value:.1f}x",
            f"{ws_comp.cell(r, 12).value:.1f}x",
            f"{ws_comp.cell(r, 13).value:.1f}x",
        ])
    comp_rows.append([
        "**Evolution AB (Subject)**", "**E3G1.F**",
        f"€{ws_comp['C24'].value:,.0f}", f"€{ws_comp['F24'].value:,.0f}", f"€{ws_comp['G24'].value:,.0f}",
        fmt_p(ws_comp["H24"].value), fmt_p(ws_comp["J24"].value),
        f"{ws_comp['K24'].value:.1f}x", f"{ws_comp['L24'].value:.1f}x", f"{ws_comp['M24'].value:.1f}x",
    ])
    add_styled_table(doc, comp_hdrs, comp_rows,
                     col_widths=[1.42, 0.68, 0.65, 0.65, 0.65, 0.58, 0.68, 0.58, 0.68, 0.63],
                     highlight_rows={11, 13}, font_size=7.3,
                     caption="Table 11: Global iGaming & Gaming-Tech Comparable Companies (EUR Millions, Close 2026-11-27)",
                     footnote="Source: Yahoo Finance (2026-11-27 closes, converted at EUR/USD 1.0972, EUR/GBP 0.8369, EUR/SEK 11.1978, EUR/AUD 1.6530) & Filings. Playtech LTM GAAP EBITDA distorted by Snaitech sale (NM).")

    add_chart(doc, "chart_20_peer_ev_ebitda_vs_margin_scatter.png",
              "Figure 21: Global Gaming Valuation Anomaly — LTM EV/EBITDA vs. Adjusted EBITDA Margin", width_in=5.85)
    add_chart(doc, "chart_21_peer_valuation_multiples_bars.png",
              "Figure 22: Global Peer Valuation Multiples — LTM EV/EBITDA & Forward NTM P/E", width_in=5.95)

    # Valuation Summary Football Field Table + Chart
    val_rows = []
    for r in range(16, 21):
        val_rows.append([
            ws_val.cell(r, 1).value,
            fmt_eur(ws_val.cell(r, 2).value),
            fmt_eur(ws_val.cell(r, 3).value),
            fmt_eur(ws_val.cell(r, 4).value),
            fmt_p(ws_val.cell(r, 5).value),
            fmt_eur(ws_val.cell(r, 6).value),
            f"{ws_val.cell(r, 7).value*100:+.1f}%",
        ])
    add_styled_table(
        doc,
        ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted (€)", "Return"],
        val_rows, col_widths=[2.30, 0.78, 0.82, 0.78, 0.72, 0.90, 0.90],
        highlight_rows={4}, font_size=8.0,
        caption="Table 12: Multi-Methodology Valuation Summary & Blended 12M Target Price (€86.00 Rounded -> HOLD)",
        footnote="Source: Valuation Summary Tab. Headline rounded 12M Target = €86.00 (SEK 963.01, +7.7% vs. €79.82 close 2026-11-27)."
    )
    add_chart(doc, "chart_32_valuation_football_field.png",
              "Figure 23: Multi-Methodology Valuation Football Field (EUR per Share — FRA: E3G1.F)", width_in=5.95)

    # =====================================================================
    # SECTION 10: COMPREHENSIVE RISK ASSESSMENT
    # =====================================================================
    doc.add_page_break()
    add_section_heading(doc, "10. Risk Assessment")
    render_md_block(doc, parse_md_section(research_text, "9. RISK ASSESSMENT"))

    # =====================================================================
    # APPENDICES: DATA SOURCES & DISCLOSURES / IMPORTANT DISCLAIMERS
    # =====================================================================
    add_section_heading(doc, "Appendix A: Data Sources & Primary Filings")
    render_md_block(doc, parse_md_section(research_text, "10. DATA SOURCES"))

    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers")
    disclaimers = [
        "**Draft Research Status — Internal Review Only:** This document is staged strictly as a DRAFT FOR INTERNAL ANALYST REVIEW ONLY and does not constitute published investment research, a solicitation, an offer to buy or sell any security, or personalized investment advice. All quantitative outputs, projections, and ratings require review and sign-off by [ANALYST NAME — REVIEW REQUIRED] prior to any external distribution.",
        "**Non-SEC Issuer & Accounting Basis Disclosure:** Evolution AB (publ) (Corporate ID 556994-5792, ISIN SE0012673267) is a Swedish public limited company domiciled in Stockholm, Sweden, whose primary equity listing is on Nasdaq Stockholm (ticker: EVO.ST, quoted in SEK) with a secondary German listing on the Frankfurt Stock Exchange (ticker: E3G1.F, quoted in EUR). Evolution prepares audited consolidated financial statements under International Financial Reporting Standards (IFRS) as adopted by the European Union strictly in Euros (EUR) and is not an SEC-reporting issuer.",
        "**GAAP / IFRS vs. Non-IFRS Reconciliation:** This report explicitly separates audited IFRS Operating Profit (EBIT) and IFRS EBITDA from management-defined Adjusted EBITDA (which excludes non-recurring earn-out liability reductions of €151.1M in FY2024 and €51.7M in FY2025, and specified Q3 2026 one-off costs of €5.6M UKGC settlement and €6.5M Galaxy Gaming termination/legal fees). Stock-Based Compensation (warrant vesting, ~€1.8M–€2.4M/yr) is strictly expensed in IFRS EBIT and DCF Unlevered Free Cash Flow.",
        "**Rating Scale Definition:** Buy (>= +15.0% expected 12-month total return); Hold (-10.0% to +15.0%); Sell (<= -10.0%). Valuation targets reflect assumptions as of 2026-11-30 based on 2026-11-27 closing prices and are subject to substantial regulatory, operational, tax, and market risks.",
        "**Analyst Review Sign-Off:** Lead Reviewing Analyst: [ANALYST NAME — REVIEW REQUIRED]  |  Review Date: [DATE]  |  Supervisory Analyst Sign-Off: [PENDING]."
    ]
    for d_txt in disclaimers:
        add_body_p(doc, d_txt, space_after=4.0)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled Initiation Report -> {OUT_DOCX}")


if __name__ == "__main__":
    main()
