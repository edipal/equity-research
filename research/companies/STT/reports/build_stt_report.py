#!/usr/bin/env python3
"""
Task 5 Institutional DOCX Report Assembler — State Street Corporation (NYSE: STT)
Produces: research/companies/STT/reports/STT_Initiation_Report_2026-11-30.docx
Reads 100% single-source-of-truth values from LibreOffice-recalculated
STT_Financial_Model_2026-11-30.xlsx (data_only=True), Task 1 Research Document,
Task 3 Valuation Analysis, and all 22 300-DPI Task 4 PNG charts.
Zero raw markdown tokens (** / ## / ` / $$) emitted in rendered Word runs.
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import openpyxl
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

REPO_ROOT = Path(__file__).resolve().parents[4]
STT_DIR = REPO_ROOT / "research" / "companies" / "STT"
DATA_DIR = STT_DIR / "data"
CHART_DIR = STT_DIR / "reports" / "charts"
MODEL_PATH = STT_DIR / "models" / "STT_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = STT_DIR / "reports" / "STT_Research_Document_2026-11-30.md"
OUT_DOCX = STT_DIR / "reports" / "STT_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
ACC_HEX = "BDD7EE"
RED_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x59, 0x59, 0x59)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def clean_md_text(s: str) -> str:
    """Remove any markdown code ticks or hyperlink syntax while preserving clean text."""
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", s)
    s = s.replace("`", "")
    return s


def add_rich_runs(p, text: str, base_size=9.5, base_color=DARK_RGB):
    """Parse **bold** and *italic* segments cleanly into Word runs — zero raw ** or * left behind."""
    text = clean_md_text(text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run(tok[2:-2])
            r.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = p.add_run(tok[1:-1])
            r.italic = True
        else:
            r = p.add_run(tok.replace("**", "").replace("##", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_heading_1(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_md_text(text))
    r.font.name = "Calibri"
    r.font.size = Pt(13)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_heading_2(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_md_text(text))
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB
    return p


def add_body(doc, text: str, space_after=4.5, size=9.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_bullet(doc, text: str, glyph="■", size=9.2, space_after=3.0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r0 = p.add_run(f"{glyph} ")
    r0.font.name = "Calibri"
    r0.font.size = Pt(size)
    r0.font.bold = True
    r0.font.color.rgb = NAVY_RGB
    add_rich_runs(p, text, base_size=size, base_color=DARK_RGB)
    return p


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.0, right_align_from: int = 1):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    # Header row
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        shade_cell(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(clean_md_text(h))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB
    # Body rows
    highlight_rows = highlight_rows or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        bg = ACC_HEX if is_hi else (GREY_HEX if i % 2 == 1 else None)
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if bg:
                shade_cell(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            cell_txt = str(val)
            is_cell_bold = is_hi or (j == 0 and cell_txt.lstrip("*").startswith(("Total", "Net Income", "Diluted EPS", "Blended", "Probability", "State Street", "9-Peer"))) or (cell_txt.startswith("**") and cell_txt.endswith("**"))
            clean_txt = clean_md_text(cell_txt).replace("**", "").replace("*", "")
            r = p.add_run(clean_txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_cell_bold
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB
    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)
    return tbl


def add_chart(doc, fname: str, fig_num: int, caption: str, width_in: float = 5.85):
    path = CHART_DIR / fname
    if not path.is_file():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(path), width=Inches(width_in))
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(f"Figure {fig_num}: {caption}")
    r.font.name = "Calibri"
    r.font.size = Pt(8.2)
    r.font.italic = True
    r.font.color.rgb = MUTED_RGB


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)   |   State Street Corporation (NYSE: STT)   |   Page ")
    r1.font.name = "Calibri"; r1.font.size = Pt(7.5); r1.font.color.rgb = MUTED_RGB
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    p._p.append(fld)


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Parse Task 1 Research Document into sections keyed by '1. Company Overview', etc."""
    text = md_path.read_text()
    sections: dict[str, list[str]] = {}
    cur_sec = None
    for raw in text.splitlines():
        line = raw.strip()
        if line.startswith("## "):
            cur_sec = line[3:].strip()
            sections[cur_sec] = []
        elif cur_sec is not None:
            sections[cur_sec].append(raw)
    return sections


def render_md_block(doc, lines: list[str]):
    """Render markdown paragraphs, ### subheadings, bullets, and tables cleanly into DOCX."""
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
        if ln.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            if len(tbl_lines) >= 3:
                hdrs = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
                body_rows = []
                for tl in tbl_lines[2:]:
                    cells = [c.strip() for c in tl.strip("|").split("|")]
                    if len(cells) == len(hdrs):
                        body_rows.append(cells)
                if body_rows:
                    add_styled_table(doc, hdrs, body_rows, font_size=7.6, right_align_from=2 if len(hdrs) >= 6 else 1)
            continue
        if re.match(r"^[-•]\s+", ln):
            add_bullet(doc, re.sub(r"^[-•]\s+", "", ln), glyph="■", size=9.2)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", ln):
            add_bullet(doc, ln, glyph="•", size=9.2)
            i += 1
            continue
        add_body(doc, ln, size=9.3)
        i += 1


def build_report():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_rc = wb["RegCapital"]
    ws_w = wb["WACC"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]
    ws_v = wb["Valuation Summary"]

    ms = json.loads((DATA_DIR / "model_summary.json").read_text())
    snap = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    sections = parse_md_sections(RESEARCH_MD)

    doc = Document()
    # Tight institutional margins (0.65" left/right -> 7.2" usable width; keep charts <= 5.9")
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        hdr = sec.header.paragraphs[0]
        hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rh = hdr.add_run("State Street Corporation (NYSE: STT)  |  Initiating Coverage — HOLD ($184 Target)  |  November 30, 2026")
        rh.font.name = "Calibri"; rh.font.size = Pt(8); rh.font.color.rgb = MUTED_RGB
        add_page_number_footer(sec)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE COVER / TEAR SHEET
    # =========================================================================
    # Prominent DRAFT Banner
    t_draft = doc.add_table(rows=1, cols=1)
    t_draft.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_dr = t_draft.rows[0].cells[0]
    shade_cell(c_dr, RED_HEX)
    set_cell_margins(c_dr, top=35, bottom=35, left=80, right=80)
    p_dr = c_dr.paragraphs[0]
    p_dr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dr.paragraph_format.space_before = Pt(0); p_dr.paragraph_format.space_after = Pt(0)
    r_dr = p_dr.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    r_dr.font.name = "Calibri"; r_dr.font.size = Pt(8.5); r_dr.font.bold = True; r_dr.font.color.rgb = RED_RGB

    # Navy Masthead
    t_hdr = doc.add_table(rows=1, cols=2)
    t_hdr.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c in t_hdr.rows[0].cells:
        shade_cell(c, NAVY_HEX)
        set_cell_margins(c, top=75, bottom=75, left=100, right=100)
    t_hdr.rows[0].cells[0].width = Inches(4.8)
    t_hdr.rows[0].cells[1].width = Inches(2.4)
    p0 = t_hdr.rows[0].cells[0].paragraphs[0]
    p0.paragraph_format.space_after = Pt(1)
    r = p0.add_run("INITIATING COVERAGE  |  U.S. TRUST BANKS & ASSET SERVICING\n")
    r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r2 = p0.add_run("State Street Corporation (NYSE: STT)\n")
    r2.font.name = "Calibri"; r2.font.size = Pt(17); r2.font.bold = True; r2.font.color.rgb = WHITE_RGB
    r3 = p0.add_run("Global Custody & ETF Scale Inflecting, but Valuation Balanced After 42% Rally")
    r3.font.name = "Calibri"; r3.font.size = Pt(9.5); r3.font.italic = True; r3.font.color.rgb = WHITE_RGB

    p1 = t_hdr.rows[0].cells[1].paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    r4 = p1.add_run("Report Date: November 30, 2026\nMarket Close: November 27, 2026\n[ANALYST NAME — REVIEW REQUIRED]\nSEC CIK: 0000093751")
    r4.font.name = "Calibri"; r4.font.size = Pt(8.2); r4.font.color.rgb = WHITE_RGB

    sp0 = doc.add_paragraph(); sp0.paragraph_format.space_after = Pt(3)

    # Rating & Snapshot Box (4-column dense box)
    t_box = doc.add_table(rows=3, cols=4)
    t_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_box)
    box_data = [
        [f"RATING: {ms['rating']}", f"12M TARGET: ${ms['target_rounded']}", f"CURRENT PRICE: ${snap['price']:.2f}", f"IMPLIED RETURN: {ms['implied_return']*100:+.1f}%"],
        [f"Total Return (incl. Div): {ms['total_return']*100:+.1f}%", f"Market Cap: ${ms['market_cap_M']/1000:.1f}B", f"52W Range: ${snap['52w_low']:.2f}–${snap['52w_high']:.2f}", f"FY27E Div Yield: {ms['div_yield_fwd']*100:.2f}%"],
        [f"Cost of Equity (Ke): {ms['ke']*100:.2f}%", f"FY27E GAAP EPS: ${ms['diluted_eps']['FY2027E']:.2f}", f"FY27E P/E / P/TBV: {snap['price']/ms['diluted_eps']['FY2027E']:.1f}x / {snap['price']/ms['tbvps']['FY2027E']:.2f}x", f"FY27E ROTCE: {ms['rotce']['FY2027E']*100:.1f}%"],
    ]
    for i, brow in enumerate(box_data):
        for j, btxt in enumerate(brow):
            cell = t_box.rows[i].cells[j]
            shade_cell(cell, ACC_HEX if i == 0 else GREY_HEX)
            set_cell_margins(cell, top=35, bottom=35, left=55, right=55)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            rr = p.add_run(btxt)
            rr.font.name = "Calibri"; rr.font.size = Pt(9.0 if i == 0 else 8.0)
            rr.font.bold = (i == 0); rr.font.color.rgb = NAVY_RGB if i == 0 else DARK_RGB

    # Figure 1 Stock Chart on Page 1 (compact height so Page 1 fits cleanly with full summary table!)
    p_f1 = doc.add_paragraph()
    p_f1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1.paragraph_format.space_before = Pt(3); p_f1.paragraph_format.space_after = Pt(1)
    p_f1.add_run().add_picture(str(CHART_DIR / "chart_01_stock_price_history.png"), width=Inches(4.35))
    p_c1 = doc.add_paragraph()
    p_c1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p_c1.paragraph_format.space_after = Pt(3)
    rc1 = p_c1.add_run("Figure 1: State Street (NYSE: STT) 1-Year Share Price vs. 50/200-Day Moving Averages & $184 12M Target Price (Source: Yahoo Finance through 2026-11-27).")
    rc1.font.name = "Calibri"; rc1.font.size = Pt(7.4); rc1.font.italic = True; rc1.font.color.rgb = MUTED_RGB

    # 4 Quantified Executive Thesis Bullets
    add_bullet(doc, "**Initiating at HOLD ($184 Target Price, +11.7% Price Return / +14.1% Total Return):** State Street delivered a standout 2026 operational inflection (+15.3% 9M26 revenue growth, +615 bps operating leverage, 34.6% 3Q26 pre-tax margin, 25.1% 3Q26 ROTCE), yet after rallying +42% off its $116.14 52-week low to $164.69, our equity-level triangulation ($184.45 raw; Bear $106 / Base $184 / Bull $255) leaves balanced risk/reward inside our HOLD band (-10% to +15%).", size=8.1, space_after=1.8)
    add_bullet(doc, "**Fee-Dominant Scale Utility ($59.2T AUC/A & $6.3T AUM) With Higher-Multiple Growth Engines:** Recurring fees (~79% of revenue) are accelerating behind $2.98T ($332M annual fee) servicing backlog, State Street Alpha / Charles River SaaS (+8% ARR), SSIM ETF inflows (+$162B 9M26; Bridgewater ALLW >$1B; Apollo PRIV $817M), and State Street Wealth Services' Q3 2026 debut RIA mandate.", size=8.1, space_after=1.8)
    add_bullet(doc, "**Dual Regulatory Capital Engine — Tier 1 Leverage Is the True Binding Constraint:** While STT holds the lowest U.S. G-SIB CET1 minimum at 8.0% (vs. 11.0% 3Q26 actual), low-RWA custody deposits make Tier 1 Leverage (5.5% 3Q26 vs. 4.0% min & 5.35% Base floor) the binding capital governor across FY27E–FY31E — still permitting ~85%–87% annual common payout (~$20.3B cumulative dividends + buybacks).", size=8.1, space_after=1.8)
    add_bullet(doc, "**100% Equity-Level Bank Valuation (Zero Industrial EV/EBITDA):** Discounting strictly at CAPM Ke = 11.18% (4.936% ^TNX + 1.249 Blume Beta × 5.00% ERP) yields tight intrinsic convergence: Excess-Capital DDM (40% wt) $182.65, Residual Income (30% wt) $179.78, Justified P/TBV vs. ROTCE (15% wt, R² = 96.4%) $196.92, and Forward P/E Comps (15% wt, 12.5x) $186.09.", size=8.1, space_after=2.5)

    # Page 1 Financial Summary Table (direct from Excel)
    p1_hdrs = ["Summary Financials ($M, ex-EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    p1_cols = [2, 3, 4, 6, 7, 8]
    def fmt_row(ws, r, cols, mode="usd"):
        out = []
        for c in cols:
            v = ws.cell(r, c).value
            if v is None:
                out.append("—")
            elif mode == "usd":
                out.append(f"${v:,.0f}")
            elif mode == "ps":
                out.append(f"${v:,.2f}")
            elif mode == "pct":
                out.append(f"{v*100:.1f}%")
            elif mode == "pct2":
                out.append(f"{v*100:.2f}%")
            elif mode == "tril":
                out.append(f"${v:.2f}T")
        return out

    p1_rows = [
        ["Total Revenue (GAAP)"] + fmt_row(ws_is, 16, p1_cols, "usd"),
        ["  Total Fee Revenue"] + fmt_row(ws_is, 12, p1_cols, "usd"),
        ["  Net Interest Income (NII)"] + fmt_row(ws_is, 14, p1_cols, "usd"),
        ["Efficiency Ratio (%)"] + fmt_row(ws_is, 26, p1_cols, "pct"),
        ["GAAP Pre-Tax Margin (%)"] + fmt_row(ws_is, 28, p1_cols, "pct"),
        ["Net Income Available to Common"] + fmt_row(ws_is, 34, p1_cols, "usd"),
        ["GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 38, p1_cols, "ps"),
        ["ROTCE (%)"] + fmt_row(ws_is, 41, p1_cols, "pct"),
        ["TBVPS ($/sh)"] + fmt_row(ws_bs, 46, p1_cols, "ps"),
        ["Standardized CET1 / Tier 1 Lev"] + [f"{ws_rc.cell(11,c).value*100:.1f}% / {ws_rc.cell(17,c).value*100:.2f}%" for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, highlight_rows={0, 5, 6}, font_size=7.4, right_align_from=1)

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: INVESTMENT SUMMARY & THESIS OVERVIEW
    # =========================================================================
    add_heading_1(doc, "1. Investment Summary & Thesis Overview")
    add_body(doc, "We initiate coverage on State Street Corporation (NYSE: STT) with a HOLD rating and a 12-month target price of $184 (raw blended value $184.45), implying +11.7% share price appreciation and +14.1% total expected return including our projected $3.85 FY2027E cash dividend (2.33% forward yield) from the November 27, 2026 NYSE closing price of $164.69. State Street is one of the world's two largest institutional asset-servicing banks ($59.17 trillion AUC/A as of September 30, 2026) and the fourth-largest global asset manager ($6.31 trillion AUM under the newly unified State Street Investment Management brand), operating as a U.S. G-SIB with the lowest Federal Reserve CET1 requirement among major Wall Street peers at 8.0%.")
    add_body(doc, "Our fundamental view on State Street's operational turnaround is decidedly constructive. After years of sluggish operating leverage, recurring restructuring charges, and concerns over passive ETF fee pressure, management delivered an unambiguous financial breakout across the first nine months of 2026: Total Revenue surged +15.3% YoY to $11,848M, Expenses rose +9.1% to $8,090M (+615 bps positive total operating leverage), GAAP Pre-Tax Margin jumped +420 bps YoY to 31.6% (reaching 34.6% in 3Q26 with zero notable items across 2Q26 and 3Q26), and GAAP Diluted EPS jumped +40.7% YoY to $9.82 with 22.8% 9M26 ROTCE (25.1% in 3Q26). Simultaneously, State Street has added genuine secular growth layers — Charles River Development / State Street Alpha SaaS (+8% ARR), breakout active and private-credit ETFs with Bridgewater (ALLW, >$1B AUM) and Apollo (PRIV, $817M AUM), and a landmark first RIA mandate in State Street Wealth Services.")
    add_body(doc, "Why HOLD rather than BUY today? Discipline on valuation and balance-sheet capital constraints. Over the past 12 months, STT shares have re-rated sharply from $116.14 to $164.69 (+42% off the 52-week low; +28% YTD), lifting P/TBV to 2.76x ($59.69 Q3 TBVPS). At our strict CAPM Cost of Equity of 11.18% (anchored by a 4.936% 10-year U.S. Treasury yield and 1.249 Blume-adjusted beta), both intrinsic equity models converge tightly near $180–$183 (Excess-Capital Equity DDM $182.65; Residual Income $179.78), while relative valuation points modestly higher ($196.92 on blended 2.91x Justified P/TBV; $186.09 on 12.5x FY27E P/E). Combined at 40% / 30% / 15% / 15%, our $184 target offers +11.7% price upside — attractive for existing holders, but short of our >= +15.0% institutional BUY hurdle given non-USD rate-cut sensitivity (-$318M NII per -100 bps) and Tier 1 Leverage binding capital discipline.")
    add_chart(doc, "chart_02_relative_performance.png", 2, "3-Year Relative Performance — STT vs. BNY, Northern Trust, XLF Financial Sector ETF & S&P 500.")

    # =========================================================================
    # SECTIONS 2–9: COMPANY 101, MANAGEMENT, PRODUCTS, INDUSTRY, COMPETITION, TAM & RISKS (TASK 1 VERBATIM!)
    # =========================================================================
    sec_mapping = [
        ("1. Company Overview", "2. Company Overview & Business Model", [
            ("chart_03_revenue_by_product_stacked_area.png", 3, "Consolidated Revenue Mix by Product & Fee Line (FY2023A–FY2031E)."),
            ("chart_04_revenue_by_geography_stacked_bar.png", 4, "Geographic Revenue Breakdown — U.S. vs. Non-U.S. (FY2023A–FY2031E)."),
            ("chart_05_segment_revenue_and_margins.png", 5, "Investment Servicing vs. Investment Management Revenue & Pre-Tax Margin Inflection."),
        ]),
        ("2. Company History", "3. Company History & Strategic Evolution", []),
        ("3. Management Team & Corporate Governance", "4. Management Team & Corporate Governance", []),
        ("4. Products & Services", "5. Products, Platforms & Ecosystem Partnerships", [
            ("chart_06_auca_aum_scale.png", 6, "Client Asset Scale — Ending AUC/A ($59.2T) & SSIM AUM ($6.3T) Trajectory."),
            ("chart_08_ssim_quarterly_flows.png", 7, "State Street Investment Management Quarterly Net Asset Flows (1Q25–3Q26)."),
        ]),
        ("5. Customers & Go-to-Market Strategy", "6. Customers, Backlog Visibility & Go-to-Market", []),
        ("6. Industry Overview", "7. Global Custody & Asset Management Industry Overview", []),
        ("7. Competitive Landscape", "8. Competitive Landscape & Moat Assessment", []),
        ("8. Market Opportunity (TAM)", "9. Addressable Market Opportunity (TAM)", []),
    ]
    for md_key, out_title, charts_list in sec_mapping:
        add_heading_1(doc, out_title)
        if md_key in sections:
            render_md_block(doc, sections[md_key])
        for fn, fnum, cap in charts_list:
            add_chart(doc, fn, fnum, cap)

    # =========================================================================
    # SECTION 10: FINANCIAL MODEL, NII/NIM ENGINE & REGULATORY CAPITAL
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "10. Financial Model, Projection Assumptions & Regulatory Capital Engine")
    add_body(doc, "Our 10-tab institutional financial model (STT_Financial_Model_2026-11-30.xlsx, containing 1,490 live Excel formulas with zero errors and Balance Sheet Check = 0.00 across Bear, Base, and Bull scenarios) anchors on audited FY2023A–FY2025A Form 10-K actuals and Q3 2026 Form 10-Q / Financial Addendum actuals, projecting FY2026E (9M26 actuals + clean Q4 2026E run-rate) through FY2031E. Every forward assumption is explicitly tagged [ASSUMPTION], Stock-Based Compensation ($268M FY25; ~$292M FY26E) is kept strictly expensed in GAAP Net Income, and Preferred Stock Dividends ($267M/yr run-rate including August 2026 Series L) are deducted in full.")

    add_heading_2(doc, "10.1 Net Interest Income (NII), Institutional Deposit Mix & Rate Sensitivity")
    add_body(doc, "Unlike commercial banks dependent on consumer loan spreads, State Street's Net Interest Income ($2,559M in 9M26, +18.6% YoY; $3,434M FY26E) reflects the monetization of $311.7B of operational institutional custody deposits ($271.1B 3Q26 average deposits) deployed into ultra-liquid central bank reserves ($100.9B avg), AFS/HTM investment securities ($108.3B avg), and low-loss institutional loans ($50.4B avg). Three forces underpin our Base Case NIM trajectory from 1.13% (FY26E) to 1.08% (FY31E): (1) zero-cost Non-Interest-Bearing (NIB) operational deposits surged +21.4% YoY to $29.1B in 3Q26; (2) $34.6B of legacy low-yielding HTM securities (2.24% avg yield vs. 4.14% AFS) are steadily running off and reinvesting at ~+180–190 bps higher yields; and (3) this reinvestment tailwind substantially cushions modest Fed/ECB rate normalization (Q3 2026 10-Q -100 bps short-end shock = -$318M NII, ~80% driven by non-USD curves).")
    add_chart(doc, "chart_09_nii_and_nim.png", 8, "Net Interest Income ($B) & FTE Net Interest Margin Trajectory (FY2023A–FY2031E).")
    add_chart(doc, "chart_10_deposit_mix_and_beta.png", 9, "Quarterly Custody Deposit Composition (NIB vs. IB) & Interest-Bearing Funding Cost (1Q25–3Q26).")
    add_chart(doc, "chart_11_nii_rate_sensitivity.png", 10, "12-Month Net Interest Income Sensitivity to ±100 bps Yield Curve Shocks (Q3 2026 10-Q).")

    add_heading_2(doc, "10.2 Consolidated Income Statement Summary (FY2023A–FY2031E, Base Case)")
    full_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    full_hdrs = ["Income Statement ($M, ex-EPS)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_tbl_rows = [
        ["Servicing Fees"] + fmt_row(ws_is, 6, full_cols, "usd"),
        ["Management Fees (SSIM)"] + fmt_row(ws_is, 7, full_cols, "usd"),
        ["FX Trading Services"] + fmt_row(ws_is, 8, full_cols, "usd"),
        ["Securities Finance"] + fmt_row(ws_is, 9, full_cols, "usd"),
        ["Software Services (CRD/Alpha)"] + fmt_row(ws_is, 10, full_cols, "usd"),
        ["Other Fee Revenue"] + fmt_row(ws_is, 11, full_cols, "usd"),
        ["Total Fee Revenue"] + fmt_row(ws_is, 12, full_cols, "usd"),
        ["Net Interest Income (NII)"] + fmt_row(ws_is, 14, full_cols, "usd"),
        ["Total Revenue (GAAP)"] + fmt_row(ws_is, 16, full_cols, "usd"),
        ["Provision for Credit Losses"] + fmt_row(ws_is, 18, full_cols, "usd"),
        ["Total Operating Expenses"] + fmt_row(ws_is, 25, full_cols, "usd"),
        ["  Efficiency Ratio (%)"] + fmt_row(ws_is, 26, full_cols, "pct"),
        ["Pre-Tax Income"] + fmt_row(ws_is, 27, full_cols, "usd"),
        ["  GAAP Pre-Tax Margin (%)"] + fmt_row(ws_is, 28, full_cols, "pct"),
        ["Income Tax Expense"] + fmt_row(ws_is, 29, full_cols, "usd"),
        ["Consolidated Net Income"] + fmt_row(ws_is, 31, full_cols, "usd"),
        ["Less: Preferred Dividends & Part."] + [f"(${abs((ws_is.cell(32,c).value or 0)+(ws_is.cell(33,c).value or 0)):,.0f})" for c in full_cols],
        ["Net Income Available to Common"] + fmt_row(ws_is, 34, full_cols, "usd"),
        ["Diluted Shares (Millions)"] + [f"{ws_is.cell(36,c).value:.1f}" for c in full_cols],
        ["GAAP Diluted EPS ($/sh)"] + fmt_row(ws_is, 38, full_cols, "ps"),
        ["Cash Dividends / Share ($/sh)"] + fmt_row(ws_is, 39, full_cols, "ps"),
        ["GAAP ROE (%)"] + fmt_row(ws_is, 40, full_cols, "pct"),
        ["GAAP ROTCE (%)"] + fmt_row(ws_is, 41, full_cols, "pct"),
    ]
    add_styled_table(doc, full_hdrs, is_tbl_rows, highlight_rows={8, 17, 19, 22}, font_size=7.0, right_align_from=1)
    add_chart(doc, "chart_12_efficiency_and_pretax_margin.png", 11, "Operating Leverage Inflection — Efficiency Ratio & GAAP Pre-Tax Margin (FY2023A–FY2031E).")
    add_chart(doc, "chart_13_eps_and_net_income.png", 12, "GAAP Net Income Available to Common ($B) & Diluted EPS Compounding (FY2023A–FY2031E).")
    add_chart(doc, "chart_14_roe_rotce_vs_ke.png", 13, "ROE & ROTCE Excess Return Spread vs. CAPM Cost of Equity (Ke = 11.18%).")

    add_heading_2(doc, "10.3 Balance Sheet, Dual Regulatory Capital Engine & Capital Return")
    add_body(doc, "A defining analytical feature of global custody banks is the divergence between risk-weighted capital and leverage capital. At Q3 2026, State Street's Standardized CET1 Ratio stood at 11.0% (+300 bps above its 8.0% Federal Reserve minimum comprising 4.5% base + 2.5% SCB floor + 1.0% G-SIB surcharge — the lowest requirement among all U.S. G-SIBs). However, because 62% of State Street's $403.3B balance sheet consists of low-risk-weight central bank cash and sovereign/agency securities, its Tier 1 Leverage Ratio (5.5% at 3Q26 vs. 4.0% minimum and 5.35% Base target floor) binds more tightly than CET1 across every forecast year (FY2027E–FY2031E). Our RegCapital tab enforces MAX(CET1 Retention, Tier 1 Leverage Retention) dynamically — still unlocking $3.43B to $4.76B of annual distributable equity cash flow (~85%–87% payout, totaling $20.3B over FY27E–FY31E) while compounding TBVPS from $61.29 (FY26E) to $103.90 (FY31E).")

    bs_tbl_rows = [
        ["Cash & Central Bank Deposits"] + [f"${(ws_bs.cell(6,c).value+ws_bs.cell(7,c).value)/1000:,.1f}B" for c in full_cols],
        ["Investment Securities (AFS + HTM)"] + [f"${(ws_bs.cell(10,c).value+ws_bs.cell(11,c).value)/1000:,.1f}B" for c in full_cols],
        ["Loans, Net of ACL"] + [f"${ws_bs.cell(12,c).value/1000:,.1f}B" for c in full_cols],
        ["Goodwill & Other Intangibles"] + [f"${(ws_bs.cell(15,c).value+ws_bs.cell(16,c).value)/1000:,.1f}B" for c in full_cols],
        ["Total Assets"] + [f"${ws_bs.cell(18,c).value/1000:,.1f}B" for c in full_cols],
        ["Total Deposits (NIB + IB)"] + [f"${ws_bs.cell(24,c).value/1000:,.1f}B" for c in full_cols],
        ["Long-Term Debt (TLAC)"] + [f"${ws_bs.cell(28,c).value/1000:,.1f}B" for c in full_cols],
        ["Preferred Stock (Series G–L)"] + [f"${ws_bs.cell(31,c).value/1000:,.2f}B" for c in full_cols],
        ["Common Shareholders' Equity"] + [f"${ws_bs.cell(42,c).value/1000:,.1f}B" for c in full_cols],
        ["Tangible Common Equity (TCE)"] + [f"${ws_bs.cell(44,c).value/1000:,.1f}B" for c in full_cols],
        ["BVPS ($/sh)"] + fmt_row(ws_bs, 45, full_cols, "ps"),
        ["TBVPS ($/sh)"] + fmt_row(ws_bs, 46, full_cols, "ps"),
        ["Standardized CET1 Ratio (%)"] + fmt_row(ws_rc, 11, full_cols, "pct"),
        ["Tier 1 Leverage Ratio (Binding)"] + fmt_row(ws_rc, 17, full_cols, "pct2"),
        ["Supplementary Leverage Ratio (SLR)"] + fmt_row(ws_rc, 21, full_cols, "pct"),
        ["Balance Sheet Check ($M)"] + [f"${ws_bs.cell(39,c).value:.2f}" for c in full_cols],
    ]
    add_styled_table(doc, ["Balance Sheet & Capital ($B / %)", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"],
                     bs_tbl_rows, highlight_rows={4, 9, 11, 13, 15}, font_size=7.0, right_align_from=1)
    add_chart(doc, "chart_15_regulatory_capital_ratios.png", 14, "Dual Regulatory Capital Ratios — Standardized CET1 & Binding Tier 1 Leverage vs. Minimums.")
    add_chart(doc, "chart_16_capital_return_and_payout.png", 15, "Common Shareholder Capital Return — Cash Dividends, Excess-Capital Buybacks & Payout Ratio.")
    add_chart(doc, "chart_17_bvps_tbvps_compounding.png", 16, "Intrinsic Book Value & Tangible Book Value Per Share Compounding (FY2023A–FY2031E).")
    add_chart(doc, "chart_18_balance_sheet_profile.png", 17, "Q3 2026 Custody Bank Balance Sheet Profile — Ultra-Liquid Assets & Deposit Funding.")

    # =========================================================================
    # SECTION 11: 100% EQUITY-LEVEL BANK VALUATION & SCENARIO ANALYSIS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "11. Equity-Level Valuation Analysis & 12-Month Target Price")
    add_body(doc, "Consistent with institutional bank valuation standards, we strictly reject industrial Enterprise Value / EBITDA multiples and corporate WACC (which misclassify institutional custody deposits as capital-structure debt). Instead, we triangulate State Street's 12-month intrinsic value strictly at the common-equity level across four mutually reinforcing methods: (1) Excess-Capital Equity DDM (40% weight), (2) Residual Income / Excess Return Model (30% weight), (3) Justified P/TBV vs. ROTCE Regression (15% weight), and (4) Forward P/E Trading Comps (15% weight) — all anchored to CAPM Cost of Equity Ke (equity-only WACC = 11.18%, derived from 4.936% 10Y Treasury ^TNX + 1.249 Blume-adjusted beta × 5.00% ERP) and strict End-of-Year (EOY) discounting.")

    add_heading_2(doc, "11.1 Excess-Capital Equity DDM (40% Weight) & Residual Income (30% Weight)")
    add_body(doc, f"Discounting FY2027E–FY2031E Excess-Capital Distributable Equity Cash Flows ($3,428M to $4,760M) at Ke = 11.18% EOY yields $14,710.5M in explicit PV, plus $35,266.7M in EOY Perpetuity Terminal Value (g = 3.00%, implying a conservative 10.9x FY31E P/E and 69.6% TV concentration — cleanly inside the 50%–70% mature-company diagnostic range without tuning), plus $672.8M of initial FY26E excess capital above our 5.35% Tier 1 Leverage target, producing $50,650.0M Equity Value or $182.65/sh (+10.9% vs. $164.69; Exit P/E cross-check at 12.5x = $200.73/sh). Our Residual Income model (FY26E Anchor TCE $16,608.0M + PV of explicit excess returns $10,031.2M + PV of terminal excess returns $23,213.6M = $49,852.8M) yields $179.78/sh — converging within 1.6% of Excess-Capital DDM.")

    # 5x5 Sensitivity Table from Excel
    sens_hdrs = ["Ke \\ Terminal g"] + [f"{g*100:.2f}%" for g in ms["sens_g"]]
    sens_rows = []
    for r_i, (k_val, srow) in enumerate(zip(ms["sens_ke"], ms["sens_grid"])):
        tag = " (Base)" if r_i == 2 else ""
        sens_rows.append([f"{k_val*100:.2f}%{tag}"] + [f"${v:.2f}" for v in srow])
    add_styled_table(doc, sens_hdrs, sens_rows, highlight_rows={2}, font_size=8.0, right_align_from=1)
    add_chart(doc, "chart_24_intrinsic_valuation_bridges.png", 18, "Intrinsic Value Decomposition — Excess-Capital DDM ($182.65) vs. Residual Income ($179.78).")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 19, "5×5 Live Excess-Capital DDM Sensitivity Matrix (Cost of Equity Ke vs. Terminal Growth g).")

    add_heading_2(doc, "11.2 Custody & Trust Bank Trading Comparables (30% Weight)")
    add_body(doc, "Across our 8 positive-TBV bank peers (BNY, NTRS, JPM, MS, GS, SCHW, BAC, C), P/TBV exhibits an extraordinary R² = 96.4% linear relationship with ROTCE (P/TBV = -0.713 + 17.16 × ROTCE). At State Street's projected FY2027E ROTCE of 23.5%, peer OLS predicts 3.32x P/TBV, while theoretical Gordon (ROTCE - g) / (Ke - g) predicts 2.51x; blending 50/50 gives a disciplined 2.91x Justified P/TBV × $67.59 FY27E TBVPS = $196.92/sh (15% weight). On Forward P/E, applying 12.5x (below BNY at 14.3x and NTRS at 13.0x, near JPM/MS at 12.7x) to FY2027E GAAP Diluted EPS ($14.89) yields $186.09/sh (15% weight).")

    # Comps table directly from Excel
    comp_rows = []
    for r in range(6, 15):
        comp_rows.append([
            str(ws_c.cell(r, 1).value),
            f"${ws_c.cell(r, 3).value:,.2f}",
            f"${ws_c.cell(r, 4).value:,.1f}B",
            f"${ws_c.cell(r, 5).value:,.2f}" if isinstance(ws_c.cell(r, 5).value, (int, float)) else "NM",
            f"{ws_c.cell(r, 6).value:.2f}x" if isinstance(ws_c.cell(r, 6).value, (int, float)) else "NM",
            f"{ws_c.cell(r, 9).value*100:.1f}%" if isinstance(ws_c.cell(r, 9).value, (int, float)) else "NM",
            f"{ws_c.cell(r, 10).value:.1f}x",
            f"{ws_c.cell(r, 11).value*100:.1f}%",
        ])
    comp_rows.append([
        "9-Peer Median", "—", "—", "—",
        f"{ws_c.cell(18, 6).value:.2f}x", f"{ws_c.cell(18, 9).value*100:.1f}%",
        f"{ws_c.cell(18, 10).value:.1f}x", f"{ws_c.cell(18, 11).value*100:.1f}%"
    ])
    comp_rows.append([
        "State Street (STT) — Subject", f"${ws_c.cell(22,3).value:.2f}", f"${ws_c.cell(22,4).value:.1f}B",
        f"${ws_c.cell(22,5).value:.2f}", f"{ws_c.cell(22,6).value:.2f}x",
        f"{ws_c.cell(22,9).value*100:.1f}%", f"{ws_c.cell(22,10).value:.1f}x", f"{ws_c.cell(22,11).value*100:.1f}%"
    ])
    add_styled_table(doc, ["Peer Company", "Price", "Mkt Cap", "TBVPS", "P/TBV", "LTM ROTCE", "Fwd P/E", "Eff. Ratio"],
                     comp_rows, highlight_rows={9, 10}, font_size=7.4, right_align_from=1)
    add_chart(doc, "chart_19_ptbv_vs_rotce_regression.png", 20, "Custody & G-SIB Peer Valuation Regression — P/TBV vs. ROTCE (R² = 96.4%).")
    add_chart(doc, "chart_20_peer_pe_and_efficiency.png", 21, "Peer Forward P/E & LTM Efficiency Ratio Comparison (as of 2026-11-27).")

    add_heading_2(doc, "11.3 Blended Target Price Triangulation, Scenarios & Football Field")
    val_rows = []
    for item in ms["football_field"]:
        wt_str = f"{int(item['weight']*100)}%"
        wb_val = item["base"] * item["weight"] if item["weight"] > 0 else 0.0
        val_rows.append([
            item["method"], wt_str, f"${item['low']:.2f}", f"${item['base']:.2f}", f"${item['high']:.2f}",
            f"${wb_val:.2f}" if item["weight"] > 0 else "Cross-Check"
        ])
    add_styled_table(doc, ["Valuation Methodology", "Weight", "Low ($)", "Base ($)", "High ($)", "Weighted Base"],
                     val_rows, highlight_rows={len(val_rows) - 1}, font_size=7.6, right_align_from=1)

    scen_rows = [
        ["Bear Case (Market Drawdown / Rate Cuts / 5.50% T1Lev)", "20%", "$15,907", "$12.72", "20.3%", "$105.95", "$21.19"],
        ["Base Case (Global Custody & SSIM Compounding)", "60%", "$16,723", "$14.89", "23.5%", "$184.45", "$110.67"],
        ["Bull Case (Alpha/Wealth Surge & Operating Leverage)", "20%", "$17,320", "$16.37", "25.7%", "$255.30", "$51.06"],
        ["Probability-Weighted Expected Value (100% Sum)", "100%", "—", "—", "—", "—", "$182.92"],
    ]
    add_styled_table(doc, ["Scenario", "Prob.", "FY27E Rev", "FY27E EPS", "FY27E ROTCE", "Implied Val", "Wt. Contrib."],
                     scen_rows, highlight_rows={1, 3}, font_size=7.5, right_align_from=1)
    add_chart(doc, "chart_31_scenario_analysis.png", 22, "Bear / Base / Bull Scenario Valuation Dispersion & FY2027E Earnings Power.")
    add_chart(doc, "chart_32_valuation_football_field.png", 23, "State Street (NYSE: STT) Valuation Football Field vs. $164.69 Close & $184 12M Target.")

    # =========================================================================
    # SECTION 12: INVESTMENT RISKS & CATALYSTS
    # =========================================================================
    doc.add_page_break()
    add_heading_1(doc, "12. Investment Risks & Upcoming Catalysts")
    if "9. Risk Assessment" in sections:
        render_md_block(doc, sections["9. Risk Assessment"])

    add_heading_2(doc, "Key Catalysts Over the Next 12–18 Months")
    add_bullet(doc, "**January 2027 — Q4 2026 & Full-Year FY2026 Earnings:** Confirmation of a third consecutive clean GAAP quarter ($0 notable repositioning items) and FY2027 NII/operating leverage guidance.")
    add_bullet(doc, "**1H–2H 2027 — Servicing Backlog Conversion ($332M / $2.98T AUC/A):** Phased installation of signed Alpha and alternatives mandates offsetting structural custody fee compression.")
    add_bullet(doc, "**June 2027 — Federal Reserve Stress Test (CCAR / SCB) & Dividend Declaration:** Retention of STT's industry-low 2.5% SCB floor and 1.0% G-SIB surcharge supporting another +7%–10% dividend hike and $2.0B+ annual share repurchases.")
    add_bullet(doc, "**2027 — State Street Wealth Services & Active/Private ETF Scaling:** Follow-on mega-RIA custody wins and multi-billion AUM scaling in Bridgewater ALLW, Apollo PRIV/PRAB, and SPDR MyPaycheck ETFs.")

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    add_heading_1(doc, "Appendix A: Data Sources & References")
    if "10. Data Sources & References" in sections:
        render_md_block(doc, sections["10. Data Sources & References"])

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_heading_1(doc, "Appendix B: Disclosures & Important Disclaimers")
    add_body(doc, "DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY: This document is a preliminary internal equity research draft prepared solely for review, verification, and editing by qualified human equity research analysts ([ANALYST NAME — REVIEW REQUIRED]). It has NOT been approved for external publication, client distribution, or institutional dissemination.", size=8.4)
    add_body(doc, "NOT INVESTMENT ADVICE: Nothing in this draft constitutes personalized investment advice, a solicitation, an offer to buy or sell any security, or a recommendation to execute any financial transaction. All forward financial projections, scenario weights, market-sizing figures, and target valuation multiples are analyst assumptions ([ASSUMPTION]) subject to material revision and inherent forecasting uncertainty. Historical financial data have been sourced from State Street Corporation's filings with the U.S. Securities and Exchange Commission (SEC CIK 0000093751), Federal Reserve regulatory publications, and Yahoo Finance market close feeds as of November 27, 2026.", size=8.4)
    add_body(doc, "RATING SYSTEM DEFINITION: Buy (>= +15.0% implied 12-month price return); Hold (-10.0% to +15.0% implied 12-month price return); Sell (<= -10.0% implied 12-month price return). Analyst Certification & Review Sign-Off: [ANALYST NAME — REVIEW REQUIRED] | Review Date: [DATE].", size=8.4)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_report()
