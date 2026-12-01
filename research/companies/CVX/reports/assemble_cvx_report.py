#!/usr/bin/env python3
"""
Chevron Corporation (NYSE: CVX) — Institutional Initiation Report DOCX Assembler (Task 5)
Assembles research/companies/CVX/reports/CVX_Initiation_Report_2026-11-30.docx
from audited Excel model (data_only=True), Research Document, Valuation Analysis,
and all 20 high-resolution (300 DPI) PNG charts with zero raw markdown artifacts.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
CVX_DIR = REPO_ROOT / "research/companies/CVX"
DATA_DIR = CVX_DIR / "data"
REP_DIR = CVX_DIR / "reports"
CHART_DIR = REP_DIR / "charts"
XLSX_PATH = CVX_DIR / "models/CVX_Financial_Model_2026-11-30.xlsx"
OUT_DOCX = REP_DIR / "CVX_Initiation_Report_2026-11-30.docx"

NAVY_HEX = "1F4E79"
SUBHDR_HEX = "D9E1F2"
ZEBRA_HEX = "F4F7FB"
ACCENT_HEX = "BDD7EE"
RED_BG_HEX = "FCE8E6"
RED_TXT = RGBColor(0x99, 0x1B, 0x1B)
NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
DARK_RGB = RGBColor(0x1A, 0x1A, 0x1A)
MUTED_RGB = RGBColor(0x55, 0x55, 0x55)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def shade_cell(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=45, bottom=45, left=80, right=80) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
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


def add_rich_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_italic: bool = False) -> None:
    """Parse **bold**, *italic*, [label](url), and `code` cleanly without leaving raw markdown tokens."""
    # Strip markdown links [label](url) -> label (url) or just label
    text = re.sub(r"\[([^\]]+)\]\((https?://[^)]+)\)", r"\1 (\2)", text)
    # Strip inline backticks cleanly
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
            r.italic = base_italic
        elif part.startswith("*") and part.endswith("*"):
            r = p.add_run(part[1:-1])
            r.italic = True
        else:
            r = p.add_run(part)
            r.italic = base_italic
        r.font.name = "Calibri"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color


def add_section_heading(doc: Document, title: str, level: int = 1) -> None:
    title = title.replace("`", "").replace("**", "").strip()
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(4 if level == 1 else 3)
    p.paragraph_format.keep_with_next = True
    if level == 1:
        pPr = p._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
        pPr.append(pBdr)
        r = p.add_run(title.upper())
        r.font.name = "Calibri"
        r.font.size = Pt(12.5)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB
    else:
        r = p.add_run(title)
        r.font.name = "Calibri"
        r.font.size = Pt(10.8)
        r.font.bold = True
        r.font.color.rgb = NAVY_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths: list[float] | None = None,
    right_align_from: int = 1,
    highlight_rows: set[int] | None = None,
    font_size: float = 8.2,
    footnote: str | None = None,
) -> None:
    highlight_rows = highlight_rows or set()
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
        set_cell_margins(cell, top=55, bottom=55, left=60, right=60)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h.replace("**", "").replace("`", ""))
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        is_hi = i in highlight_rows
        bg = ACCENT_HEX if is_hi else (ZEBRA_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            shade_cell(cell, bg)
            set_cell_margins(cell, top=38, bottom=38, left=60, right=60)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j < right_align_from else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            s_val = str(val).strip()
            is_bold = is_hi or (s_val.startswith("**") and s_val.endswith("**"))
            clean = s_val.replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_bold
            r.font.color.rgb = DARK_RGB

    if col_widths:
        for row in tbl.rows:
            for j, w in enumerate(col_widths):
                if j < len(row.cells):
                    row.cells[j].width = Inches(w)

    if footnote:
        pf = doc.add_paragraph()
        pf.paragraph_format.space_before = Pt(2)
        pf.paragraph_format.space_after = Pt(6)
        r = pf.add_run(footnote)
        r.font.name = "Calibri"
        r.font.size = Pt(7.6)
        r.font.italic = True
        r.font.color.rgb = MUTED_RGB
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)


def add_chart(doc: Document, filename: str, fig_num: int, caption: str, width_in: float = 5.95) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(CHART_DIR / filename), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r1 = p_cap.add_run(f"Figure {fig_num}: ")
    r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = NAVY_RGB
    r2 = p_cap.add_run(caption)
    r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.italic = True; r2.font.color.rgb = MUTED_RGB


def render_markdown_section(doc: Document, md_text: str) -> None:
    """Render clean Markdown prose, bullet lists, and tables into Word elements (zero raw MD tokens)."""
    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line or line == "---":
            i += 1
            continue
        if line.startswith("> "):
            i += 1
            continue
        if line.startswith("### "):
            add_section_heading(doc, line[4:].strip(), level=2)
            i += 1
            continue
        if line.startswith("## "):
            add_section_heading(doc, line[3:].strip(), level=1)
            i += 1
            continue
        # Table block
        if line.startswith("|") and i + 1 < len(lines) and lines[i + 1].strip().startswith("|---"):
            hdrs = [c.strip() for c in line.strip("|").split("|")]
            i += 2
            trows = []
            hi = set()
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if len(cells) == len(hdrs):
                    if any(k in cells[0].lower() for k in ["total ", "blended ", "probability-weighted", "peer median", "u.s. peer", "implied equity", "implied intrinsic", "net income attributable", "free cash flow", "rating /", "weighted average cost"]):
                        hi.add(len(trows))
                    trows.append(cells)
                i += 1
            # Check if next line is an italic source footnote
            fn = None
            if i < len(lines) and lines[i].strip().startswith("*Source"):
                fn = lines[i].strip().strip("*")
                i += 1
            add_styled_table(doc, hdrs, trows, right_align_from=1, highlight_rows=hi, font_size=7.9, footnote=fn)
            continue
        # Bullet or numbered list
        if re.match(r"^([-*•]|\d+\.)\s+", line):
            m = re.match(r"^([-*•]|\d+\.)\s+(.*)$", line)
            bullet_prefix = "▪  " if m.group(1) in ("-", "*", "•") else f"{m.group(1)} "
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.22)
            p.paragraph_format.first_line_indent = Inches(-0.14)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.5)
            p.paragraph_format.line_spacing = 1.12
            rb = p.add_run(bullet_prefix)
            rb.font.name = "Calibri"; rb.font.size = Pt(9.2); rb.font.bold = True; rb.font.color.rgb = NAVY_RGB
            add_rich_runs(p, m.group(2), base_size=9.3)
            i += 1
            continue
        # Footnote paragraph
        if line.startswith("*") and line.endswith("*") and len(line) > 4:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(5)
            add_rich_runs(p, line.strip("*"), base_size=8.0, base_color=MUTED_RGB, base_italic=True)
            i += 1
            continue
        # Standard paragraph
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4.5)
        p.paragraph_format.line_spacing = 1.14
        add_rich_runs(p, line, base_size=9.5)
        i += 1


def split_md_by_h2(md_path: Path) -> dict[str, str]:
    txt = md_path.read_text()
    sections: dict[str, str] = {}
    cur_key = "_intro"
    buf: list[str] = []
    for line in txt.splitlines():
        if line.startswith("## "):
            sections[cur_key] = "\n".join(buf).strip()
            cur_key = line[3:].strip()
            buf = []
        else:
            buf.append(line)
    sections[cur_key] = "\n".join(buf).strip()
    return sections


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  Chevron Corporation (NYSE: CVX)  |  Page ")
    r1.font.name = "Calibri"; r1.font.size = Pt(7.8); r1.font.color.rgb = MUTED_RGB
    fld1 = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    p._p.append(fld1)
    r2 = p.add_run(" of ")
    r2.font.name = "Calibri"; r2.font.size = Pt(7.8); r2.font.color.rgb = MUTED_RGB
    fld2 = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="NUMPAGES"/>')
    p._p.append(fld2)

    header = section.header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("INITIATING COVERAGE: CHEVRON CORPORATION (NYSE: CVX)  |  SELL  |  PT: $185  |  NOVEMBER 30, 2026")
    hr.font.name = "Calibri"; hr.font.size = Pt(7.8); hr.font.color.rgb = NAVY_RGB; hr.font.bold = True


def main() -> None:
    snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_comp = wb["Comparable Companies"]

    res_secs = split_md_by_h2(REP_DIR / "CVX_Research_Document_2026-11-30.md")
    val_secs = split_md_by_h2(REP_DIR / "CVX_Valuation_Analysis_2026-11-30.md")

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        add_page_number_footer(sec)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (Fits cleanly on Page 1!)
    # =========================================================================
    # Draft Banner
    t_ban = doc.add_table(rows=1, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_b = t_ban.rows[0].cells[0]
    shade_cell(c_b, RED_BG_HEX)
    set_cell_margins(c_b, top=35, bottom=35, left=80, right=80)
    pb = c_b.paragraphs[0]
    pb.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pb.paragraph_format.space_before = Pt(0); pb.paragraph_format.space_after = Pt(0)
    rb = pb.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)")
    rb.font.name = "Calibri"; rb.font.size = Pt(8.5); rb.font.bold = True; rb.font.color.rgb = RED_TXT

    # Navy Title Masthead
    t_hd = doc.add_table(rows=1, cols=2)
    t_hd.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_hd.rows[0].cells
    shade_cell(c_l, NAVY_HEX); shade_cell(c_r, NAVY_HEX)
    set_cell_margins(c_l, top=60, bottom=60, left=95, right=40)
    set_cell_margins(c_r, top=60, bottom=60, left=40, right=95)
    c_l.width = Inches(5.15); c_r.width = Inches(2.05)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_before = Pt(0); pl.paragraph_format.space_after = Pt(1)
    r_ic = pl.add_run("INITIATING COVERAGE  |  INTEGRATED OIL & GAS\n")
    r_ic.font.name = "Calibri"; r_ic.font.size = Pt(8.2); r_ic.font.bold = True; r_ic.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    r_co = pl.add_run("CHEVRON CORPORATION (NYSE: CVX)")
    r_co.font.name = "Calibri"; r_co.font.size = Pt(14.5); r_co.font.bold = True; r_co.font.color.rgb = WHITE_RGB

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_before = Pt(0); pr.paragraph_format.space_after = Pt(0)
    r_dt = pr.add_run("November 30, 2026\nMarket Close: Nov 27, 2026\n[ANALYST NAME — REVIEW REQUIRED]")
    r_dt.font.name = "Calibri"; r_dt.font.size = Pt(8.0); r_dt.font.color.rgb = WHITE_RGB

    # Headline Callout Box (Rating + Key Market Data)
    t_box = doc.add_table(rows=2, cols=5)
    t_box.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_box, color="CCCCCC")
    box_data = [
        [("RATING", "SELL", RED_TXT), ("12M TARGET PRICE", "$185", NAVY_RGB), ("CURRENT PRICE", "$212.45", DARK_RGB),
         ("IMPLIED RETURN", "-12.9% (-9.6% Total)", RED_TXT), ("DIVIDEND YIELD", "3.35% ($7.12/sh)", NAVY_RGB)],
        [("MARKET CAP (DIL.)", "$417.5B", DARK_RGB), ("ENTERPRISE VALUE", "$443.9B", DARK_RGB), ("NET DEBT (Q3'26)", "$20.7B (0.4x CFFO)", DARK_RGB),
         ("52-WEEK RANGE", "$146.49 – $236.48", DARK_RGB), ("BEAR / BASE / BULL", "$64 / $192 / $318", NAVY_RGB)],
    ]
    for ri in range(2):
        for ci in range(5):
            lbl, val, clr = box_data[ri][ci]
            cell = t_box.rows[ri].cells[ci]
            shade_cell(cell, "EEF4FA" if ri == 0 else "FFFFFF")
            set_cell_margins(cell, top=30, bottom=30, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            rl = p.add_run(lbl + "\n")
            rl.font.name = "Calibri"; rl.font.size = Pt(6.8); rl.font.bold = True; rl.font.color.rgb = MUTED_RGB
            rv = p.add_run(val)
            rv.font.name = "Calibri"; rv.font.size = Pt(10.0 if ri == 0 else 8.4); rv.font.bold = True; rv.font.color.rgb = clr

    # Page 1 Headline Hook & 4 Quantified Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(4); p_hook.paragraph_format.space_after = Pt(3)
    p_hook.paragraph_format.line_spacing = 1.06
    r_h1 = p_hook.add_run("Elite Post-Hess Upstream Franchise, But Peak-Cycle Valuation Caps Risk/Reward: ")
    r_h1.font.name = "Calibri"; r_h1.font.size = Pt(9.2); r_h1.font.bold = True; r_h1.font.color.rgb = NAVY_RGB
    r_h2 = p_hook.add_run(
        "We initiate coverage on Chevron Corporation (NYSE: CVX) with a SELL rating and $185 12-month target price "
        "(-12.9% price return; -9.6% total return incl. 3.35% yield). Following 2026's geopolitical $94/bbl YTD Brent and "
        "98%-utilization U.S. refining super-cycle, CVX trades at 7.6x LTM EV/EBITDA (61% above global peer median) and "
        "capitalizes ~$82–$84/bbl perpetual crude—leaving asymmetric downside under mid-cycle $75/bbl Brent normalization."
    )
    r_h2.font.name = "Calibri"; r_h2.font.size = Pt(8.6); r_h2.font.color.rgb = DARK_RGB

    p1_bullets = [
        ("Hess/Guyana Victory & TCO Harvest Drive Structural Growth: ",
         "Closed $48B all-stock Hess deal (Jul. 18, 2025) after winning Guyana Stabroek ICC arbitration, scaling worldwide output from 3,723 kboe/d (FY25A) to 4,520 kboe/d (FY30E) as Stabroek targets 1.7M gross b/d and TCO's post-FGP cash harvest accelerates ($1.0B Q3'26 loan repayment)."),
        ("Cost Reset & Bakken Midstream Restructuring Lower Breakeven: ",
         "Delivering $3B–$4B structural cost reductions by YE2026, $1B Hess synergies, and an Oct. 6, 2026 Hess Midstream LP restructuring cutting Bakken midstream costs ~50% while deconsolidating $3.7B debt and $4.7B NCI."),
        ("AA- Fortress Balance Sheet & 39-Year Dividend Streak: ",
         "9M 2026 FCF of $28.5B cut Net Debt to $20.7B (9.6% net debt ratio; 0.4x Net Debt/CFFO), funding a $7.12/sh dividend (+4.1% YoY) and $10.8B–$14.0B/yr Base Case buybacks."),
        ("Valuation Discipline Over Momentum: ",
         "Blended $185 PT (50% DCF Perp $192.18 at 8.59% WACC & 2.0% g; 25% FY27E EV/EBITDA $196.91 at 7.25x; 25% FY27E P/E $157.76 at 13.5x) aligns tightly with our probability-weighted DCF of $185.43/sh."),
    ]
    for lead, body in p1_bullets:
        pb = doc.add_paragraph()
        pb.paragraph_format.left_indent = Inches(0.16)
        pb.paragraph_format.first_line_indent = Inches(-0.12)
        pb.paragraph_format.space_before = Pt(0.5); pb.paragraph_format.space_after = Pt(1.5)
        pb.paragraph_format.line_spacing = 1.04
        r_sq = pb.add_run("■  "); r_sq.font.name = "Calibri"; r_sq.font.size = Pt(8.0); r_sq.font.color.rgb = NAVY_RGB
        r_ld = pb.add_run(lead); r_ld.font.name = "Calibri"; r_ld.font.size = Pt(8.2); r_ld.font.bold = True; r_ld.font.color.rgb = DARK_RGB
        r_bd = pb.add_run(body); r_bd.font.name = "Calibri"; r_bd.font.size = Pt(8.2); r_bd.font.color.rgb = DARK_RGB

    # Embedded Figure 1 (compact for Page 1 so entire tear sheet fits on Page 1!)
    add_chart(doc, "chart_01_stock_performance.png", 1, "Chevron (CVX) 3-Year Indexed Price Performance vs. XLE & S&P 500 (Close 2026-11-27)", width_in=4.35)

    # Page 1 Compact Financial Summary Table (FY2023A–FY2028E)
    p1_hdr = ["Summary Financials ($M / per sh)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    ann_map = {r["year"]: r for r in snap["annual"]}
    sel_yrs = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    p1_rows = [
        ["Dated Brent Crude ($/bbl)"] + [f"${ann_map[y]['brent']:.1f}" for y in sel_yrs],
        ["Worldwide Production (kboe/d)"] + [f"{ann_map[y]['prod_total']:,.0f}" for y in sel_yrs],
        ["Total Revenues & Other Income ($M)"] + [f"${ann_map[y]['total_rev']:,.0f}" for y in sel_yrs],
        ["GAAP EBITDA ($M, SBC Expensed)"] + [f"${ann_map[y]['ebitda']:,.0f}" for y in sel_yrs],
        ["Diluted GAAP EPS ($/sh)"] + [f"${ann_map[y]['eps']:.2f}" for y in sel_yrs],
        ["Free Cash Flow ($M)"] + [f"${ann_map[y]['fcf']:,.0f}" for y in sel_yrs],
        ["Implied EV / EBITDA (at $212.45)"] + [f"{snap['headline']['ev']/ann_map[y]['ebitda']:.1f}x" for y in sel_yrs],
        ["Implied P / E (at $212.45)"] + [f"{212.45/ann_map[y]['eps']:.1f}x" for y in sel_yrs],
    ]
    add_styled_table(
        doc, p1_hdr, p1_rows, right_align_from=1, highlight_rows={3, 4, 5}, font_size=7.4,
        footnote="Sources: CVX Form 10-K (FY23-FY25), Q3 2026 Form 10-Q, Coverage Model Base Case (CVX_Financial_Model_2026-11-30.xlsx)."
    )

    doc.add_page_break()

    # =========================================================================
    # BODY SECTIONS (Verifying ALL 20 Charts & Full Model Tables Are Embedded!)
    # =========================================================================
    fig_counter = 2

    # Section 1: Company Overview, History & Strategic Evolution
    add_section_heading(doc, "1. Company Overview, History & Strategic Evolution", level=1)
    render_markdown_section(doc, res_secs["1. Company Overview, History & Strategic Evolution"])
    add_chart(doc, "chart_06_proved_reserves.png", fig_counter, "Chevron Net Proved Reserves Composition & Hess Addition (YE2023–YE2025)"); fig_counter += 1

    # Section 2: Executive Leadership & Corporate Governance
    add_section_heading(doc, "2. Executive Leadership & Corporate Governance", level=1)
    render_markdown_section(doc, res_secs["2. Executive Leadership & Corporate Governance"])

    # Section 3: Business Segments, Asset Portfolio & Operating Drivers
    add_section_heading(doc, "3. Business Segments, Asset Portfolio & Operating Drivers", level=1)
    render_markdown_section(doc, res_secs["3. Business Segments, Asset Portfolio & Operating Drivers"])
    add_chart(doc, "chart_05_production_ramp.png", fig_counter, "Worldwide Net Oil-Equivalent Production Ramp by Region (FY2021A–FY2030E Base Case)"); fig_counter += 1
    add_chart(doc, "chart_02_brent_realizations.png", fig_counter, "Dated Brent Crude Benchmark & Chevron Liquids Realizations (FY2021A–FY2030E)"); fig_counter += 1
    add_chart(doc, "chart_03_revenue_by_segment.png", fig_counter, "Total Revenues & Other Income by Operating Segment (FY2021A–FY2030E Base Case)"); fig_counter += 1
    add_chart(doc, "chart_04_revenue_by_geography.png", fig_counter, "External Sales & Operating Revenues by Geography: U.S. vs. International"); fig_counter += 1
    add_chart(doc, "chart_12_equity_affiliates_tco.png", fig_counter, "Equity Affiliate Income & Post-FGP Cash Distribution Inflection (TCO Harvest)"); fig_counter += 1
    add_chart(doc, "chart_13_segment_earnings_mix.png", fig_counter, "Segment After-Tax Earnings Mix: Upstream vs. Downstream (FY2023A–9M 2026A)"); fig_counter += 1
    add_chart(doc, "chart_14_refining_capacity.png", fig_counter, "Chevron Global Refining Operable Capacity Footprint & California Exposure"); fig_counter += 1
    add_chart(doc, "chart_15_cost_reduction_trajectory.png", fig_counter, "Structural Cost Transformation: Consolidated Cash OpEx & Unit Cost per BOE"); fig_counter += 1

    # Section 4: Integrated Oil Accounting Precision & Financial Performance
    add_section_heading(doc, "4. Integrated Oil Accounting Precision & Historical Performance", level=1)
    render_markdown_section(doc, res_secs["4. Integrated Oil Accounting Precision & Financial Statement Quality"])
    render_markdown_section(doc, res_secs["5. Historical Financial Performance & Capital Allocation (FY2021A–9M 2026A)"])

    add_chart(doc, "chart_07_ebitda_margin.png", fig_counter, "GAAP EBITDA ($B, SBC Expensed) and EBITDA Margin Trajectory (FY2021A–FY2030E)"); fig_counter += 1
    add_chart(doc, "chart_08_earnings_eps.png", fig_counter, "Net Income & Diluted EPS Cycle: 2026 Super-Cycle vs. Mid-Cycle Normalization"); fig_counter += 1
    add_chart(doc, "chart_09_fcf_capex.png", fig_counter, "Operating Cash Flow, Capital Expenditures, and Free Cash Flow Generation ($B)"); fig_counter += 1
    add_chart(doc, "chart_10_capital_returns.png", fig_counter, "Shareholder Capital Returns (Dividends & Share Repurchases) vs. Free Cash Flow"); fig_counter += 1
    add_chart(doc, "chart_11_balance_sheet_leverage.png", fig_counter, "AA- Balance Sheet Fortress: Post-Hess Deleveraging & Net Debt Ratio"); fig_counter += 1

    # Section 5: Live-Extracted 3-Statement Financial Model Tables (FY2023A–FY2030E from Excel!)
    doc.add_page_break()
    add_section_heading(doc, "5. Integrated Financial Model Projections (FY2023A–FY2030E Base Case)", level=1)
    p_mintro = doc.add_paragraph()
    p_mintro.paragraph_format.space_after = Pt(4)
    add_rich_runs(
        p_mintro,
        "The financial schedules below are extracted programmatically from our audited 9-tab Excel model "
        "(CVX_Financial_Model_2026-11-30.xlsx; 1,272 live formulas, zero formula errors, zero balance-sheet or cash-tie-out "
        "discrepancies across Bear, Base, and Bull scenarios). All figures are in USD millions unless otherwise noted.",
        base_size=9.3
    )

    # Table 5A: Consolidated Income Statement (FY2023A-FY2030E: cols 5..12 on IS)
    add_section_heading(doc, "5.1 Consolidated Income Statement (FY2023A–FY2030E)", level=2)
    is_hdr = ["Income Statement ($M)"] + [ws_is.cell(5, c).value for c in range(5, 13)]
    is_row_map = [
        (6, "Sales & Other Operating Revenues", False),
        (7, "Income from Equity Affiliates", False),
        (8, "Other Income (Loss)", False),
        (9, "Total Revenues & Other Income", True),
        (11, "Purchased Crude Oil & Products", False),
        (12, "Operating Expenses (incl. SBC)", False),
        (13, "SG&A Expenses (incl. SBC)", False),
        (14, "Exploration Expenses", False),
        (15, "DD&A", False),
        (16, "Excise, Production & Other Taxes", False),
        (19, "Operating Income (EBIT — GAAP)", True),
        (20, "Interest & Debt Expense", False),
        (22, "Income Before Tax (EBT)", False),
        (23, "Income Tax Expense", False),
        (27, "Net Income Attributable to CVX", True),
        (32, "GAAP EBITDA (SBC Expensed)", True),
        (28, "Diluted Shares (M)", False),
        (29, "Diluted EPS ($/sh)", True),
        (36, "Dividends Per Share ($/sh)", False),
    ]
    is_rows, is_hi = [], set()
    for r_idx, lbl, hi in is_row_map:
        if hi: is_hi.add(len(is_rows))
        vals = []
        for c in range(5, 13):
            v = ws_is.cell(r_idx, c).value
            if r_idx in (29, 36): vals.append(f"${v:.2f}")
            elif r_idx == 28: vals.append(f"{v:,.1f}")
            else: vals.append(f"{v:,.0f}")
        is_rows.append([lbl] + vals)
    add_styled_table(doc, is_hdr, is_rows, right_align_from=1, highlight_rows=is_hi, font_size=7.4,
                     footnote="Source: Audited CVX_Financial_Model_2026-11-30.xlsx (Income Statement tab). SBC strictly expensed.")

    # Table 5B: Consolidated Cash Flow Statement (FY2023A-FY2030E: cols 5..12 on CF)
    add_section_heading(doc, "5.2 Consolidated Cash Flow Statement (FY2023A–FY2030E)", level=2)
    cf_hdr = ["Cash Flow Statement ($M)"] + [ws_cf.cell(5, c).value for c in range(5, 13)]
    cf_row_map = [
        (6, "Net Income (Consolidated)", False),
        (7, "DD&A", False),
        (9, "Affiliate Cash Dist. vs. Earnings", False),
        (11, "Change in Operating Working Capital", False),
        (13, "Cash Flow from Operations (CFFO)", True),
        (16, "Capital Expenditures", False),
        (17, "Proceeds from Asset Sales", False),
        (18, "Affiliate Loan Repayments (TCO)", False),
        (19, "Cash Flow from Investing (CFI)", True),
        (21, "Net ST Debt Borrowings/(Repay)", False),
        (22, "Net LT Debt Issuances/(Repay)", False),
        (23, "Common Cash Dividends Paid", False),
        (24, "Share Repurchases (Treasury)", False),
        (26, "Cash Flow from Financing (CFF)", True),
        (29, "Ending Cash & Restricted Cash", False),
        (33, "Free Cash Flow (CFFO - CapEx)", True),
    ]
    cf_rows, cf_hi = [], set()
    for r_idx, lbl, hi in cf_row_map:
        if hi: cf_hi.add(len(cf_rows))
        cf_rows.append([lbl] + [f"{ws_cf.cell(r_idx, c).value:,.0f}" for c in range(5, 13)])
    add_styled_table(doc, cf_hdr, cf_rows, right_align_from=1, highlight_rows=cf_hi, font_size=7.4,
                     footnote="Source: Audited CVX_Financial_Model_2026-11-30.xlsx (Cash Flow Statement tab). CF Ending Cash ties to BS = $0.00.")

    # Table 5C: Consolidated Balance Sheet Summary (FY2023A-Q3'26A-FY2030E: cols 5..13 -> pick 5,6,7,8,9,10,11,13)
    add_section_heading(doc, "5.3 Consolidated Balance Sheet & Leverage Summary (FY2023A–FY2030E)", level=2)
    bs_sel_cols = [5, 6, 7, 8, 9, 10, 11, 13]  # 23A, 24A, 25A, Q3'26A, 26E, 27E, 28E, 30E
    bs_hdr = ["Balance Sheet ($M)"] + [ws_bs.cell(5, c).value for c in bs_sel_cols]
    bs_row_map = [
        (6, "Cash & Restricted Cash (Note 3)", False),
        (38, "Unrestricted Cash & ST Inv. (Memo)", False),
        (11, "Total Current Assets", False),
        (12, "Investments & Advances (Affiliates)", False),
        (13, "PP&E, Net", False),
        (16, "TOTAL ASSETS", True),
        (23, "Total Current Liabilities", False),
        (24, "Long-Term Debt (incl. Fin. Leases)", False),
        (27, "Total Liabilities", False),
        (32, "CVX Stockholders' Equity", False),
        (33, "Noncontrolling Interests (NCI)", False),
        (35, "TOTAL LIABILITIES & EQUITY", True),
        (37, "Total Gross Debt", False),
        (39, "Net Debt (Ex-Restricted Cash)", True),
        (40, "Net Debt Ratio (%)", False),
        (36, "Balance Sheet Check (= 0.00)", False),
    ]
    bs_rows, bs_hi = [], set()
    for r_idx, lbl, hi in bs_row_map:
        if hi: bs_hi.add(len(bs_rows))
        vals = []
        for c in bs_sel_cols:
            v = ws_bs.cell(r_idx, c).value
            if r_idx == 40: vals.append(f"{v*100:.1f}%")
            elif r_idx == 36: vals.append(f"{v:.2f}")
            else: vals.append(f"{v:,.0f}")
        bs_rows.append([lbl] + vals)
    add_styled_table(doc, bs_hdr, bs_rows, right_align_from=1, highlight_rows=bs_hi, font_size=7.4,
                     footnote="Source: Audited CVX_Financial_Model_2026-11-30.xlsx (Balance Sheet tab). Balance Check = 0.00 across Bear/Base/Bull.")

    # Section 6: Global Energy Industry & Competitive Landscape
    doc.add_page_break()
    add_section_heading(doc, "6. Global Energy Industry Overview & Competitive Landscape", level=1)
    render_markdown_section(doc, res_secs["6. Global Energy Industry Overview, Macro Cycles & TAM Sizing"])
    render_markdown_section(doc, res_secs["7. Competitive Landscape & Peer Benchmarking"])
    add_chart(doc, "chart_16_peer_ev_ebitda_scatter.png", fig_counter, "Peer Valuation Scatter: LTM EV/EBITDA vs. LTM EBITDA Margin (Close 2026-11-27)"); fig_counter += 1
    add_chart(doc, "chart_17_peer_pe_divyield.png", fig_counter, "Peer Comparison: Consensus Forward P/E vs. Annualized Dividend Yield"); fig_counter += 1

    # Section 7: Comprehensive Valuation Analysis (from Task 3 Valuation_Analysis.md + Charts 18, 28, 32)
    doc.add_page_break()
    add_section_heading(doc, "7. Valuation Analysis: WACC, DCF, Sensitivities & Football Field", level=1)
    for sec_k in [
        "1. Executive Valuation Summary & Recommendation",
        "2. Capital Structure, Diluted Share Count & Enterprise Value Bridge",
        "4. Discounted Cash Flow (DCF) Valuation",
    ]:
        render_markdown_section(doc, val_secs[sec_k])
    add_chart(doc, "chart_18_dcf_ev_bridge.png", fig_counter, "DCF Valuation Waterfall: Implied Enterprise Value to Equity Value Bridge ($B)"); fig_counter += 1

    render_markdown_section(doc, val_secs["5. Five-by-Five Live DCF Sensitivity Matrices"])
    add_chart(doc, "chart_28_dcf_sensitivity_heatmap.png", fig_counter, "DCF Perpetuity 2-Way Sensitivity Heatmap: WACC vs. Terminal Growth Rate (g)"); fig_counter += 1

    render_markdown_section(doc, val_secs["6. Relative Valuation (Peer Comps) & Football Field Reconciliation"])
    render_markdown_section(doc, val_secs["7. Bear / Base / Bull Scenario Analysis & Rating Triggers"])
    add_chart(doc, "chart_32_valuation_football_field.png", fig_counter, "Chevron Corporation (NYSE: CVX) — Valuation Football Field & Scenario Range"); fig_counter += 1

    # Section 8: Comprehensive Risk Assessment
    doc.add_page_break()
    add_section_heading(doc, "8. Comprehensive Risk Assessment", level=1)
    render_markdown_section(doc, res_secs["8. Comprehensive Risk Assessment (12 Material Risks Across 4 Categories)"])

    # Appendix A: Data Sources & References
    add_section_heading(doc, "Appendix A: Data Sources & Primary Regulatory References", level=1)
    render_markdown_section(doc, res_secs["9. Data Sources & References"])

    # Appendix B: Disclosures & Important Disclaimers
    add_section_heading(doc, "Appendix B: Disclosures, Draft Status & Important Disclaimers", level=1)
    disclaimers = [
        ("DRAFT STATUS — INTERNAL ANALYST REVIEW ONLY: ",
         "This initiating coverage report and all accompanying financial models, valuation analyses, charts, and living thesis documents are preliminary DRAFTS prepared exclusively for internal institutional research review by [ANALYST NAME — REVIEW REQUIRED]. None of these materials have been approved for external publication, client distribution, or trade execution."),
        ("NOT INVESTMENT ADVICE: ",
         "Nothing contained herein constitutes personalized investment advice, legal or tax advice, or an offer or solicitation to buy, sell, or hold any security, commodity, or derivative instrument. Investors should conduct independent due diligence and consult registered financial professionals before making any investment decision."),
        ("RATING METHODOLOGY & DISCLOSURE: ",
         "Standardized 12-month investment ratings reflect expected price appreciation relative to current closing price: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), and SELL (<= -10.0%). Chevron's SELL rating (-12.9% implied price return to $185 target vs. $212.45 close on November 27, 2026) reflects mid-cycle commodity normalization ($75/bbl Brent) relative to peak-cycle equity pricing."),
        ("SOURCE INTEGRITY & FORWARD-LOOKING ASSUMPTIONS: ",
         "All historical financial statements (FY2021A–FY2025A and 9M 2026A / Q3 2026A) are reconciled directly to Chevron Corporation's audited SEC Form 10-K (filed February 24, 2026), Form 10-Q (filed November 5, 2026), and Form 8-K filings. Forward projections (FY2026E–FY2030E), commodity price decks, WACC inputs, and scenario probabilities represent explicit analyst assumptions subject to material commodity, geopolitical, operational, and regulatory uncertainty."),
    ]
    for lead, body in disclaimers:
        pd_p = doc.add_paragraph()
        pd_p.paragraph_format.space_before = Pt(2); pd_p.paragraph_format.space_after = Pt(4)
        pd_p.paragraph_format.line_spacing = 1.12
        r1 = pd_p.add_run(lead); r1.font.name = "Calibri"; r1.font.size = Pt(8.5); r1.font.bold = True; r1.font.color.rgb = NAVY_RGB
        r2 = pd_p.add_run(body); r2.font.name = "Calibri"; r2.font.size = Pt(8.5); r2.font.color.rgb = MUTED_RGB

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc.save(OUT_DOCX)
    print(f"Assembled institutional DOCX -> {OUT_DOCX} (embedded {fig_counter - 1} figures)")


if __name__ == "__main__":
    main()
