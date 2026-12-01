#!/usr/bin/env python3
"""Programmatic Institutional Initiating Coverage DOCX Assembler for Arm Holdings plc (NASDAQ: ARM).

Assembles: research/companies/ARM/reports/ARM_Initiation_Report_2026-11-30.docx
Pulls:
  - Task 1 prose verbatim (cleaned of raw markdown syntax) from ARM_Research_Document_2026-11-30.md
  - Task 2/3 live cached tables directly from ARM_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Task 3 valuation narrative from ARM_Valuation_Analysis_2026-11-30.md
  - Task 4 300-DPI PNG charts (all 20 figures) from research/companies/ARM/reports/charts/
"""

from __future__ import annotations

import re
from pathlib import Path
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path("research/companies/ARM")
MODEL_PATH = ROOT / "models" / "ARM_Financial_Model_2026-11-30.xlsx"
RESEARCH_MD = ROOT / "reports" / "ARM_Research_Document_2026-11-30.md"
VAL_MD = ROOT / "reports" / "ARM_Valuation_Analysis_2026-11-30.md"
CHART_DIR = ROOT / "reports" / "charts"
OUT_DOCX = ROOT / "reports" / "ARM_Initiation_Report_2026-11-30.docx"

HEX_NAVY = "1F4E79"
HEX_LTBLUE = "D9E1F2"
HEX_SUB = "E9EDF4"
HEX_TOTAL = "BDD7EE"
HEX_GREY = "F2F2F2"
HEX_CRIMSON = "C00000"
HEX_AMBER_BG = "FFF2CC"

RGB_NAVY = RGBColor(0x1F, 0x4E, 0x79)
RGB_CHARCOAL = RGBColor(0x26, 0x26, 0x26)
RGB_GREY = RGBColor(0x59, 0x59, 0x59)
RGB_CRIMSON = RGBColor(0xC0, 0x00, 0x00)
RGB_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=35, bottom=35, left=65, right=65) -> None:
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
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{HEX_NAVY}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'  <w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=RGB_CHARCOAL, base_bold=False, base_italic=False) -> None:
    """Parse inline **bold**, *italic*, and `code` cleanly into native Word runs with zero raw markdown tokens."""
    # Remove any markdown code backticks cleanly
    clean = text.replace("`", "")
    # Split on **...** first, then *...*
    tokens = re.split(r"(\*\*[^*]+\*\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            inner = tok[2:-2]
            r = p.add_run(inner)
            r.font.name = "Calibri"
            r.font.size = Pt(base_size)
            r.font.bold = True
            r.font.italic = base_italic
            r.font.color.rgb = base_color
        else:
            sub_toks = re.split(r"(\*[^*]+\*)", tok)
            for st in sub_toks:
                if not st:
                    continue
                if st.startswith("*") and st.endswith("*") and len(st) > 2:
                    r = p.add_run(st[1:-1])
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.bold = base_bold
                    r.font.italic = True
                    r.font.color.rgb = base_color
                else:
                    r = p.add_run(st)
                    r.font.name = "Calibri"
                    r.font.size = Pt(base_size)
                    r.font.bold = base_bold
                    r.font.italic = base_italic
                    r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    clean_title = title.replace("`", "").replace("**", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 2.5)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{HEX_NAVY}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(clean_title.upper())
        r.font.name = "Calibri"
        r.font.size = Pt(12.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY
    else:
        r = p.add_run(clean_title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGB_NAVY


def add_body_para(doc: Document, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_rich_runs(p, text, base_size=size)


def add_bullet(doc: Document, text: str, symbol: str = "■ ", size: float = 9.2, space_after: float = 3.0) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.18)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.10
    r_sym = p.add_run(symbol)
    r_sym.font.name = "Calibri"
    r_sym.font.size = Pt(size)
    r_sym.font.bold = True
    r_sym.font.color.rgb = RGB_NAVY
    add_rich_runs(p, text, base_size=size)


def add_styled_table(doc: Document, headers: list[str], rows: list[list[str]], *,
                     font_size: float = 8.0, highlight_last: bool = False,
                     bold_row_indices: set[int] | None = None,
                     col_widths: list[float] | None = None,
                     right_align_from: int = 1, caption: str | None = None) -> None:
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(5)
        pc.paragraph_format.space_after = Pt(2)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        rc.font.name = "Calibri"
        rc.font.size = Pt(9.0)
        rc.font.bold = True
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
        cell = hdr_row.cells[j]
        shade_cell(cell, HEX_NAVY)
        set_cell_margins(cell, top=40, bottom=40, left=45, right=45)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = RGB_WHITE

    bold_set = bold_row_indices or set()
    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_last = highlight_last and (i == len(rows) - 1)
        is_bold = is_last or (i in bold_set)
        bg = HEX_TOTAL if is_last else (HEX_SUB if is_bold else (HEX_GREY if i % 2 == 1 else "FFFFFF"))
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=30, bottom=30, left=45, right=45)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            txt = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(txt)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold or (j == 0 and is_last)
            r.font.color.rgb = RGB_CHARCOAL

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Inches(w)

    ps = doc.add_paragraph()
    ps.paragraph_format.space_before = Pt(0)
    ps.paragraph_format.space_after = Pt(3)


def add_chart(doc: Document, fname: str, fig_num: int, title: str, width_in: float = 5.95) -> None:
    p_path = CHART_DIR / fname
    if not p_path.is_file():
        return
    p_cap = doc.add_paragraph()
    p_cap.paragraph_format.space_before = Pt(6)
    p_cap.paragraph_format.space_after = Pt(2)
    p_cap.paragraph_format.keep_with_next = True
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(9.0)
    r1.font.bold = True
    r1.font.color.rgb = RGB_NAVY
    r2 = p_cap.add_run(title)
    r2.font.name = "Calibri"
    r2.font.size = Pt(9.0)
    r2.font.bold = True
    r2.font.color.rgb = RGB_CHARCOAL

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(0)
    p_img.paragraph_format.space_after = Pt(5)
    p_img.add_run().add_picture(str(p_path), width=Inches(width_in))


def render_md_section(doc: Document, md_text: str, heading_prefix: str) -> None:
    """Extract a specific '## <heading_prefix>' section from markdown and render paragraphs, subheadings, bullets, and tables cleanly."""
    lines = md_text.splitlines()
    start = -1
    for i, l in enumerate(lines):
        if l.strip().startswith(f"## {heading_prefix}"):
            start = i + 1
            break
    if start < 0:
        return
    sec_lines = []
    for i in range(start, len(lines)):
        if lines[i].strip().startswith("## ") or lines[i].strip() == "---":
            break
        sec_lines.append(lines[i])

    i = 0
    while i < len(sec_lines):
        line = sec_lines[i].strip()
        if not line:
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        # Markdown table block
        if line.startswith("|") and i + 1 < len(sec_lines) and sec_lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip().replace("**", "").replace("`", "") for c in line.strip("|").split("|")]
            i += 2
            t_rows = []
            while i < len(sec_lines) and sec_lines[i].strip().startswith("|"):
                rcells = [c.strip() for c in sec_lines[i].strip().strip("|").split("|")]
                if len(rcells) == len(hdrs):
                    t_rows.append(rcells)
                i += 1
            if t_rows:
                add_styled_table(doc, hdrs, t_rows, font_size=7.8, right_align_from=1)
            continue
        # Bullet or numbered list
        if re.match(r"^[-•]\s+", line):
            add_bullet(doc, re.sub(r"^[-•]\s+", "", line), symbol="▪ ", size=9.2)
            i += 1
            continue
        if re.match(r"^\d+\.\s+", line):
            m = re.match(r"^(\d+\.)\s+(.*)", line)
            add_bullet(doc, m.group(2), symbol=f"{m.group(1)} ", size=9.2)
            i += 1
            continue
        # Regular paragraph
        add_body_para(doc, line)
        i += 1


def add_header_footer(doc: Document) -> None:
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    # Running header (pages 2+)
    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY  |  Arm Holdings plc (NASDAQ: ARM) — Initiating Coverage  |  November 30, 2026")
    hr.font.name = "Calibri"
    hr.font.size = Pt(7.5)
    hr.font.color.rgb = RGB_GREY
    # Running footer with page number
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr1 = fp.add_run("Arm Holdings plc (ARM) | SELL | Target Price: $102.00 | Page ")
    fr1.font.name = "Calibri"
    fr1.font.size = Pt(7.5)
    fr1.font.color.rgb = RGB_GREY
    fld = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w"))
    fp._p.append(fld)


def fmt_m(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"({abs(v):,.0f})" if v < 0 else f"{v:,.0f}"


def fmt_pct(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"{v*100:.1f}%"


def fmt_eps(v) -> str:
    if v is None or isinstance(v, str):
        return str(v or "—")
    return f"${v:,.2f}"


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_wacc = wb["WACC"]
    ws_dcf = wb["DCF"]
    ws_comps = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    res_md = RESEARCH_MD.read_text()
    val_md = VAL_MD.read_text()

    doc = Document()
    # Page Setup: Letter, tight 0.65" margins -> 7.2" printable width (dense institutional layout)
    for sec in doc.sections:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)
    add_header_footer(doc)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL INITIATING COVERAGE TEAR SHEET
    # =========================================================================
    # Top Draft Notice Banner
    p_draft = doc.add_paragraph()
    p_draft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_draft.paragraph_format.space_before = Pt(0)
    p_draft.paragraph_format.space_after = Pt(4)
    pPr = p_draft._p.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{HEX_AMBER_BG}"/>'))
    r_dr = p_draft.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    r_dr.font.name = "Calibri"
    r_dr.font.size = Pt(8.0)
    r_dr.font.bold = True
    r_dr.font.color.rgb = RGB_CRIMSON

    # Header Banner Table (Title left, Rating Box right)
    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_left, c_right = hdr_tbl.rows[0].cells
    c_left.width = Inches(5.05)
    c_right.width = Inches(2.15)
    shade_cell(c_left, HEX_NAVY)
    shade_cell(c_right, HEX_CRIMSON)
    set_cell_margins(c_left, top=70, bottom=70, left=100, right=80)
    set_cell_margins(c_right, top=70, bottom=70, left=80, right=80)

    pl1 = c_left.paragraphs[0]
    pl1.paragraph_format.space_after = Pt(2)
    r = pl1.add_run("INITIATING COVERAGE  |  SEMICONDUCTORS & COMPUTE IP")
    r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.bold = True; r.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)
    pl2 = c_left.add_paragraph()
    pl2.paragraph_format.space_after = Pt(2)
    r = pl2.add_run("Arm Holdings plc (NASDAQ: ARM)")
    r.font.name = "Calibri"; r.font.size = Pt(17); r.font.bold = True; r.font.color.rgb = RGB_WHITE
    pl3 = c_left.add_paragraph()
    pl3.paragraph_format.space_after = Pt(0)
    r = pl3.add_run("World-Class Compute Franchise, Priced Beyond Perfection: Initiating at SELL ($102.00 PT)")
    r.font.name = "Calibri"; r.font.size = Pt(9.5); r.font.italic = True; r.font.color.rgb = RGBColor(0xE9, 0xED, 0xF4)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr1.paragraph_format.space_after = Pt(1)
    r = pr1.add_run("RATING: SELL")
    r.font.name = "Calibri"; r.font.size = Pt(14); r.font.bold = True; r.font.color.rgb = RGB_WHITE
    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr2.paragraph_format.space_after = Pt(1)
    r = pr2.add_run("12M Target Price: $102.00")
    r.font.name = "Calibri"; r.font.size = Pt(10.5); r.font.bold = True; r.font.color.rgb = RGB_WHITE
    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pr3.paragraph_format.space_after = Pt(0)
    r = pr3.add_run("Price: $171.55 | Return: -40.5%")
    r.font.name = "Calibri"; r.font.size = Pt(8.5); r.font.color.rgb = RGB_WHITE

    # Compact Market & Valuation Snapshot Strip (2 rows x 6 cols)
    snap_tbl = doc.add_table(rows=2, cols=6)
    snap_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(snap_tbl)
    snap_items = [
        ("Report / Close Date", "Nov 30 / Nov 27, 2026"),
        ("Current Price / 52W", "$171.55 ($100.02–$452.70)"),
        ("Diluted Market Cap", "$187.5B (1,093.0M shs)"),
        ("Enterprise Value", "$183.3B (Net Cash $4.2B*)"),
        ("WACC / Term g / Exit", "11.59% / 3.50% / 28.0x"),
        ("Bear / Base / Bull", "$51.72 / $102.42 / $160.44"),
    ]
    for j, (k, v) in enumerate(snap_items):
        c0 = snap_tbl.rows[0].cells[j]
        c1 = snap_tbl.rows[1].cells[j]
        shade_cell(c0, HEX_LTBLUE); shade_cell(c1, "FFFFFF")
        set_cell_margins(c0, top=22, bottom=22, left=35, right=35)
        set_cell_margins(c1, top=22, bottom=22, left=35, right=35)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k); r0.font.name = "Calibri"; r0.font.size = Pt(7.5); r0.font.bold = True; r0.font.color.rgb = RGB_NAVY
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(v); r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.bold = True; r1.font.color.rgb = RGB_CHARCOAL

    # Page 1 Figure 1 (sleek aspect ratio so entire Tear Sheet + full Financial Summary Table fit cleanly on Page 1!)
    add_chart(doc, "chart_01_stock_price_performance.png", 1,
              "Arm Holdings plc (ARM) Post-IPO Price Performance vs. S&P 500 & SOX (2023-09-14 to 2026-11-27)", width_in=5.45)

    # 4 Quantified Executive Thesis Bullets
    p_th = doc.add_paragraph()
    p_th.paragraph_format.space_before = Pt(0)
    p_th.paragraph_format.space_after = Pt(1.5)
    r = p_th.add_run("INVESTMENT THESIS HIGHLIGHTS")
    r.font.name = "Calibri"; r.font.size = Pt(9.0); r.font.bold = True; r.font.color.rgb = RGB_NAVY

    add_bullet(doc, "**Irreplaceable Moat, Priced Beyond Perfection:** Arm commands >99% smartphone share, >50% top-hyperscaler server share (>60% by end-CY26), and record Q2 FY27 revenue ($1,443M, +27% YoY). Even down -62.1% from its June 2026 peak ($452.70), $171.55 ($187.5B MCap) implies **33.6x LTM Rev** & **152.1x LTM GAAP EBITDA**—pricing in Bull execution ($160.44) with -40.5% downside to our **$102.00** PT.", size=8.1, space_after=1.5)
    add_bullet(doc, "**Severe Economic SBC Drag Omitted by Non-GAAP Multiples:** Equity-settled SBC hit $1,052M in FY26A (21.4% of rev) and $719M in H1 FY27A (26.3%), with **$3,406.6M unrecognized SBC** vesting over 1.5 years (Q2 FY27 Note 10) and $649M LTM cash tax withholdings. Treating SBC strictly as an expense in UFCF anchors Perpetuity DCF at **$45.38/sh** and Exit Multiple DCF (28.0x FY31E GAAP EBITDA) at **$119.48/sh**.", size=8.1, space_after=1.5)
    add_bullet(doc, "**Arm AGI CPU Silicon Dilutes Gross Margin & Risks Partner Friction:** Scaling Arm AGI CPU to $2.0B over FY27E–FY28E and $4.0B by FY31E drives a 25.6% 5Y rev CAGR ($15.4B FY31E), but compresses blended GAAP GM from **97.5% to 86.2%** [ASSUMPTION], adds foundry commitments ($200M advance H1 CY27), and competes with top licensees (QCOM, NVDA, AWS, GOOGL, MSFT).", size=8.1, space_after=1.5)
    add_bullet(doc, "**Related-Party Quality (~30% of Rev) & SoftBank Pledge Overhang:** SoftBank affiliates ($704.4M FY26A; **$616.4M unbilled contract assets**) and deconsolidated Arm China ($790.6M FY26A; $16.0M Q2 audit write-off) drove 30.5% of FY26A revenue. SoftBank controls **86.4%** (13.6% float) and has **pledged 72.0% of Arm (769.0M shares)** under its margin loan facility.", size=8.1, space_after=2.0)

    # Compact Financial Summary Table on Page 1 (FY24A-FY29E extracted directly from Excel!)
    p1_cols = [4, 5, 6, 8, 9, 10]  # FY24A, FY25A, FY26A, FY27E, FY28E, FY29E
    p1_hdrs = ["Financial Summary ($M, FYE Mar 31)", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E"]
    p1_rows = [
        ["Total Revenue ($M)"] + [fmt_m(ws_is.cell(6, c).value) for c in p1_cols],
        ["  YoY Revenue Growth (%)"] + [fmt_pct(ws_is.cell(7, c).value) for c in p1_cols],
        ["GAAP Gross Margin (%)"] + [fmt_pct(ws_is.cell(10, c).value) for c in p1_cols],
        ["GAAP Operating Income / EBIT ($M)"] + [fmt_m(ws_is.cell(15, c).value) for c in p1_cols],
        ["GAAP EBITDA (SBC Expensed, $M)"] + [fmt_m(ws_is.cell(33, c).value) for c in p1_cols],
        ["GAAP Net Income ($M)"] + [fmt_m(ws_is.cell(24, c).value) for c in p1_cols],
        ["GAAP Diluted EPS ($)"] + [fmt_eps(ws_is.cell(29, c).value) for c in p1_cols],
        ["Non-GAAP Diluted EPS ($, Memo)"] + [fmt_eps(ws_is.cell(40, c).value) for c in p1_cols],
        ["Free Cash Flow (CFO - CapEx, $M)"] + [fmt_m(ws_cf.cell(33, c).value) for c in p1_cols],
    ]
    add_styled_table(doc, p1_hdrs, p1_rows, font_size=7.3, bold_row_indices={0, 4, 6},
                     col_widths=[2.55, 0.77, 0.77, 0.77, 0.77, 0.77, 0.77])
    p_fn = doc.add_paragraph()
    p_fn.paragraph_format.space_before = Pt(0); p_fn.paragraph_format.space_after = Pt(0)
    rfn = p_fn.add_run("*Net Cash & Non-Operating Investments = $3,621M Cash/ST Inv + $599M Equity Investments - $54M Finance Leases = $4,166M ($0 bank debt; ASC 842 operating leases of $480M excluded). Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%. Source: SEC Filings & ARM Financial Model [ASSUMPTION].")
    rfn.font.name = "Calibri"; rfn.font.size = Pt(7.0); rfn.font.italic = True; rfn.font.color.rgb = RGB_GREY

    doc.add_page_break()

    # =========================================================================
    # SECTION 1-9: COMPANY RESEARCH 101 + EMBEDDED OPERATIONAL CHARTS
    # =========================================================================
    add_section_heading(doc, "1. Company Overview & Business Model", level=1)
    render_md_section(doc, res_md, "1. Company Overview")
    add_chart(doc, "chart_02_total_revenue_growth.png", 2, "Consolidated Revenue & YoY Growth Trajectory (FY22A–FY31E)")
    add_chart(doc, "chart_05_quarterly_revenue_progression.png", 3, "Quarterly Revenue Momentum (Royalty vs. License) & ACV Progression (Q1 FY26A–Q3 FY27E)")

    add_section_heading(doc, "2. Company History & Strategic Evolution", level=1)
    render_md_section(doc, res_md, "2. Company History")

    add_section_heading(doc, "3. Management Team & Corporate Governance", level=1)
    render_md_section(doc, res_md, "3. Management Team")
    add_chart(doc, "chart_15_hyperscaler_share_and_ownership.png", 4, "Hyperscaler Server Share Inflection & SoftBank Ownership/Margin-Loan Pledge Structure")

    add_section_heading(doc, "4. Products, Compute Subsystems (CSS) & Arm AGI CPU", level=1)
    render_md_section(doc, res_md, "4. Products & Services")
    add_chart(doc, "chart_03_revenue_by_product_stacked_area.png", 5, "Revenue Disaggregation by Offering: Core IP vs. Arm AGI CPU Ramp (FY24A–FY31E)")

    add_section_heading(doc, "5. Customers, Related Parties & Go-to-Market Strategy", level=1)
    render_md_section(doc, res_md, "5. Customers & Go-to-Market")
    add_chart(doc, "chart_04_revenue_by_geography_stacked_bar.png", 6, "Revenue by Geography — Customer Headquarters Basis (FY24A–FY31E)")
    add_chart(doc, "chart_06_related_party_concentration.png", 7, "Related-Party Revenue Concentration (~30%) & SoftBank Unbilled Contract Assets")

    add_section_heading(doc, "6. Industry Overview & Regulatory Backdrop", level=1)
    render_md_section(doc, res_md, "6. Industry Overview")

    add_section_heading(doc, "7. Competitive Landscape & Moat Assessment", level=1)
    render_md_section(doc, res_md, "7. Competitive Landscape")

    add_section_heading(doc, "8. Market Opportunity (TAM / SAM)", level=1)
    render_md_section(doc, res_md, "8. Market Opportunity")

    # =========================================================================
    # SECTION 9: FINANCIAL MODELING, PROJECTION ASSUMPTIONS & MARGIN/CASH QUALITY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "9. Financial Analysis, Projection Assumptions & Earnings Quality", level=1)
    add_body_para(doc, "Our 5-year integrated 3-statement model (FY2027E–FY2031E, anchored to audited FY2022A–FY2026A Form 20-F actuals and unaudited H1 FY2027A Form 6-K results) reflects a fundamental transition in Arm's financial profile. While top-line compounding accelerates to a **25.6% 5-year CAGR** ($4,920M FY26A to $15,406M FY31E [ASSUMPTION]) on the back of hyperscaler Neoverse CSS royalties and the March 2026 launch of **Arm AGI CPU** ($250M FY27E, $1,750M FY28E, scaling to $4,025M FY31E), investors must account for three structural shifts: (1) blended GAAP gross-margin compression from **97.5% to 86.2%** as 50%–55% gross-margin merchant silicon scales; (2) persistent Stock-Based Compensation (**$3,406.6M unrecognized** as of September 30, 2026 vesting over 1.5 years) that drives a **2,730 bps LTM wedge** between Non-GAAP (44.0%) and GAAP (16.7%) operating margins; and (3) elevated CapEx ($545M FY26A; $586M–$770M FY27E–FY31E) plus cash tax withholdings on vested RSUs ($529M FY26A; $649M LTM).")

    add_chart(doc, "chart_07_gross_margin_mix_bridge.png", 8, "Structural Gross Margin Dilution as Production Silicon (Arm AGI CPU) Scales (FY24A–FY31E)")
    add_chart(doc, "chart_08_opex_and_rd_intensity.png", 9, "GAAP R&D & SG&A Investment vs. Operating Leverage Trajectory (FY22A–FY31E)")
    add_chart(doc, "chart_09_gaap_vs_nongaap_margin_gap.png", 10, "GAAP vs. Non-GAAP Operating Margin Spread — The Economic Cost of SBC (FY22A–FY31E)")
    add_chart(doc, "chart_10_sbc_and_tax_withholding_cash_drain.png", 11, "Equity-Settled SBC Expense vs. Real Cash Tax Withholding Outflows (FY24A–FY31E)")
    add_chart(doc, "chart_11_ebitda_and_net_income_trajectory.png", 12, "GAAP EBITDA (SBC Expensed) & GAAP Net Income Scaling Trajectory (FY22A–FY31E)")
    add_chart(doc, "chart_12_eps_gaap_vs_nongaap.png", 13, "GAAP vs. Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)")
    add_chart(doc, "chart_13_cash_flow_and_capex_ramp.png", 14, "Operating Cash Flow, CapEx Ramp & SBC-Expensed DCF UFCF (FY22A–FY31E)")
    add_chart(doc, "chart_14_balance_sheet_liquidity_and_contract_assets.png", 15, "Fortress Net-Cash Liquidity Build vs. Receivables & Contract Assets (FY23A–FY31E)")

    # =========================================================================
    # SECTION 10: VALUATION ANALYSIS, PEER COMPS & SCENARIO SENSITIVITY
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "10. Valuation Analysis, Peer Comps & Scenario Synthesis", level=1)
    render_md_section(doc, val_md, "Executive Valuation Summary")
    render_md_section(doc, val_md, "1. Base Case Financial Projections")
    render_md_section(doc, val_md, "2. Gross-Capitalization WACC Build")
    render_md_section(doc, val_md, "3. Discounted Cash Flow (DCF) Valuation")
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", 16, "Dual 5×5 Live-Formula DCF Sensitivity Heatmaps (WACC × Terminal g & WACC × Exit Multiple)")

    render_md_section(doc, val_md, "4. Comparable Company Analysis")
    add_chart(doc, "chart_17_peer_comps_ev_rev_vs_growth.png", 17, "Peer Comps Scatter: EV / LTM Revenue vs. YoY Revenue Growth (ARM Outlier at 33.6x)")
    add_chart(doc, "chart_18_peer_comps_margins_and_ebitda_mult.png", 18, "Peer Benchmarking: EV / LTM GAAP EBITDA & GAAP EBITDA Margin (%)")

    render_md_section(doc, val_md, "5. Blended 12-Month Target Price")
    add_chart(doc, "chart_16_scenario_comparison.png", 19, "Bear / Base / Bull Scenario Implied Valuation vs. Current Market Price ($171.55)")
    add_chart(doc, "chart_32_valuation_football_field.png", 20, "Arm Holdings plc (NASDAQ: ARM) — Valuation Football Field Summary")

    render_md_section(doc, val_md, "6. Key Catalysts & Risk/Reward Triggers")

    # =========================================================================
    # SECTION 11: INVESTMENT RISKS & THESIS-INVALIDATION FACTORS
    # =========================================================================
    add_section_heading(doc, "11. Comprehensive Risk Assessment & Thesis-Invalidation Triggers", level=1)
    render_md_section(doc, res_md, "9. Risk Assessment")

    # =========================================================================
    # APPENDIX A: FULL CONSOLIDATED FINANCIAL STATEMENTS (FROM EXCEL MODEL)
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Consolidated Financial Statements (Model Extract)", level=1)

    # Full Income Statement Table (FY24A-FY31E)
    is_cols_app = [4, 5, 6, 8, 9, 10, 11, 12]
    is_hdrs_app = ["Income Statement ($M)", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    is_row_spec = [
        (6, "Total Revenue", fmt_m), (7, "  YoY Growth (%)", fmt_pct),
        (8, "Cost of Revenue", fmt_m), (9, "GAAP Gross Profit", fmt_m), (10, "  GAAP Gross Margin (%)", fmt_pct),
        (11, "Research & Development", fmt_m), (12, "Selling, General & Admin", fmt_m), (13, "Restructuring & Other", fmt_m),
        (15, "GAAP Operating Income (EBIT)", fmt_m), (16, "  GAAP EBIT Margin (%)", fmt_pct),
        (17, "Interest Income, Net", fmt_m), (18, "Equity Investments, Net", fmt_m), (19, "Other Non-Op, Net", fmt_m),
        (20, "Pre-Tax Income (EBT)", fmt_m), (21, "Income Tax Expense/(Benefit)", fmt_m),
        (24, "GAAP Net Income", fmt_m), (27, "Diluted Shares (M)", fmt_m), (29, "GAAP Diluted EPS ($)", fmt_eps),
        (32, "Total D&A (Memo)", fmt_m), (33, "GAAP EBITDA (SBC Expensed)", fmt_m), (35, "Stock-Based Comp (Memo)", fmt_m),
        (38, "Non-GAAP Operating Income", fmt_m), (40, "Non-GAAP Diluted EPS ($)", fmt_eps),
    ]
    is_tbl_rows = [[lbl] + [fn(ws_is.cell(r, c).value) for c in is_cols_app] for r, lbl, fn in is_row_spec]
    add_styled_table(doc, is_hdrs_app, is_tbl_rows, font_size=7.3, bold_row_indices={0, 3, 8, 15, 17, 19, 21},
                     caption="Table A-1: Consolidated Income Statement — US GAAP Primary with Non-GAAP Memo (FY2024A–FY2031E)")

    # Full Cash Flow Statement Table (FY24A-FY31E)
    cf_row_spec = [
        (6, "GAAP Net Income", fmt_m), (7, "Depreciation & Amortization", fmt_m), (8, "Stock-Based Compensation", fmt_m),
        (15, "Operating Cash Flow (CFO)", fmt_m), (17, "Capital Expenditures (PP&E)", fmt_m), (18, "Intangible Purchases", fmt_m),
        (19, "Acquisitions / (Divestitures)", fmt_m), (21, "Investing Cash Flow (CFI)", fmt_m),
        (25, "Tax Withholding on Vested RSUs", fmt_m), (26, "Financing Cash Flow (CFF)", fmt_m),
        (30, "Ending Cash & Equivalents", fmt_m), (33, "Free Cash Flow (CFO - CapEx)", fmt_m), (34, "  FCF Margin (%)", fmt_pct),
    ]
    cf_tbl_rows = [[lbl] + [fn(ws_cf.cell(r, c).value) for c in is_cols_app] for r, lbl, fn in cf_row_spec]
    add_styled_table(doc, is_hdrs_app, cf_tbl_rows, font_size=7.3, bold_row_indices={3, 7, 9, 10, 11},
                     caption="Table A-2: Consolidated Statement of Cash Flows (FY2024A–FY2031E)")

    # Full Balance Sheet Table (FY24A-FY31E)
    bs_cols_app = [3, 4, 5, 6, 7, 8, 9, 10, 11]  # FY24A, FY25A, FY26A, Q2FY27A, FY27E..FY31E
    bs_hdrs_app = ["Balance Sheet ($M)", "FY24A", "FY25A", "FY26A", "Q2FY27A", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
    bs_row_spec = [
        (6, "Cash & Equivalents", fmt_m), (7, "Short-Term Investments", fmt_m), (8, "Accounts Receivable, Net", fmt_m),
        (9, "Contract Assets (Current)", fmt_m), (11, "Total Current Assets", fmt_m),
        (12, "Property & Equipment, Net", fmt_m), (15, "Equity Investments", fmt_m), (16, "Goodwill", fmt_m),
        (17, "Intangible Assets, Net", fmt_m), (22, "Total Assets", fmt_m),
        (30, "Total Current Liabilities", fmt_m), (37, "Total Liabilities", fmt_m),
        (39, "Additional Paid-In Capital", fmt_m), (41, "Retained Earnings", fmt_m),
        (42, "Total Shareholders' Equity", fmt_m), (44, "Balance Check (Assets - L&E)", fmt_m),
        (48, "Gross Debt (Finance Leases)", fmt_m), (50, "Net Cash (Excl. Op Leases)", fmt_m),
    ]
    bs_tbl_rows = [[lbl] + [fn(ws_bs.cell(r, c).value) for c in bs_cols_app] for r, lbl, fn in bs_row_spec]
    add_styled_table(doc, bs_hdrs_app, bs_tbl_rows, font_size=7.0, bold_row_indices={4, 9, 11, 14, 15, 17},
                     caption="Table A-3: Consolidated Balance Sheet (FY2024A–FY2031E; Balance Check = $0.00 Every Period)")

    # =========================================================================
    # APPENDIX B: DATA SOURCES & PRIMARY CITATIONS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Data Sources & Primary Filing References", level=1)
    render_md_section(doc, res_md, "10. Data Sources")

    # =========================================================================
    # APPENDIX C: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix C: Disclosures & Important Disclaimers", level=1)
    add_body_para(doc, "**DRAFT STATUS — FOR INTERNAL ANALYST REVIEW ONLY:** This equity research initiation draft has been prepared solely for internal institutional review by [ANALYST NAME — REVIEW REQUIRED]. It has NOT been approved for external distribution, publication, or client dissemination, and does NOT constitute personalized investment advice, a solicitation, or an offer to buy or sell any security.", size=8.5)
    add_body_para(doc, "**ANALYTICAL INTEGRITY & ASSUMPTION DISCLOSURE:** All historical financial figures are sourced directly from Arm Holdings plc's U.S. SEC Form 20-F (filed May 26, 2026), Form 6-K interim financial statements and shareholder letters (filed May 6, July 29, November 4, and November 23, 2026), and peer SEC filings, cross-verified via automated XBRL reconciliation. Market prices and benchmark yields reflect November 27, 2026 closing data (Yahoo Finance). All forward-looking estimates (FY2027E–FY2031E), scenario weights, beta/ERP inputs, Arm AGI CPU gross margins, and valuation multiples represent explicit analyst assumptions ([ASSUMPTION]) subject to material revision. GAAP and Non-GAAP figures are explicitly separated and reconciled; Stock-Based Compensation is strictly treated as a real economic expense in GAAP EBIT and DCF Unlevered Free Cash Flow.", size=8.5)
    add_body_para(doc, "**RATING DEFINITIONS:** Buy = 12-month expected total return >= +15.0%; Hold = -10.0% to +15.0%; Sell = <= -10.0%. Past performance is not indicative of future results. Investors should consult qualified financial advisors before making any investment decision.", size=8.5)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Successfully assembled {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
