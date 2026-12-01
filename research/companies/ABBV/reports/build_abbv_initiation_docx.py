#!/usr/bin/env python3
"""
Task 5: Institutional Initiating Coverage Report Assembly (.docx) for AbbVie Inc. (NYSE: ABBV)
Reads live cached values directly from LibreOffice-recalculated ABBV_Financial_Model_2026-11-30.xlsx,
incorporates Task 1 prose, Task 3 valuation analysis, and all 20 300-DPI Task 4 PNG charts.
Zero raw markdown tokens (**, ##, backticks) in rendered output.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
import openpyxl
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# Paths
REPO_ROOT = Path(__file__).resolve().parents[4]
ABBV_DIR = REPO_ROOT / "research" / "companies" / "ABBV"
DATA_DIR = ABBV_DIR / "data"
MODELS_DIR = ABBV_DIR / "models"
REPORTS_DIR = ABBV_DIR / "reports"
CHARTS_DIR = REPORTS_DIR / "charts"

XLSX_PATH = MODELS_DIR / "ABBV_Financial_Model_2026-11-30.xlsx"
RES_MD = REPORTS_DIR / "ABBV_Research_Document_2026-11-30.md"
VAL_MD = REPORTS_DIR / "ABBV_Valuation_Analysis_2026-11-30.md"
SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())
OUT_DOCX = REPORTS_DIR / "ABBV_Initiation_Report_2026-11-30.docx"

# Colors
NAVY_HEX = "1F4E79"
SUB_HEX = "D9E1F2"
TOTAL_HEX = "BDD7EE"
GRAY_HEX = "F2F2F2"
WARN_HEX = "FCE4D6"

NAVY_RGB = RGBColor(0x1F, 0x4E, 0x79)
STEEL_RGB = RGBColor(0x2E, 0x75, 0xB6)
DARK_RGB = RGBColor(0x22, 0x22, 0x22)
MUTED_RGB = RGBColor(0x55, 0x55, 0x55)
RED_RGB = RGBColor(0x9C, 0x00, 0x06)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def set_cell_shading(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=40, bottom=40, left=70, right=70) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="BFBFBF") -> None:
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


def prevent_row_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def repeat_header_row(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def add_inline_formatted_runs(p, text: str, base_size: float = 9.5, base_color=DARK_RGB, base_italic=False) -> None:
    """Parse **bold**, *italic*, and `code` cleanly into Word runs without leaving raw markdown tokens."""
    # Remove markdown links [label](url) -> label
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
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
            r.italic = base_italic
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            r = p.add_run(tok[2:-2])
            r.bold = True
            r.italic = base_italic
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
        r.italic = base_italic


def add_section_heading(doc, title: str) -> None:
    clean_t = title.replace("`", "").replace("**", "").replace("*", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="2" w:color="{NAVY_HEX}"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(clean_t.upper())
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = NAVY_RGB


def add_sub_heading(doc, title: str) -> None:
    clean_t = title.replace("`", "").replace("**", "").replace("*", "")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(clean_t)
    r.font.name = "Calibri"
    r.font.size = Pt(10.5)
    r.font.bold = True
    r.font.color.rgb = STEEL_RGB


def add_body_para(doc, text: str, space_after: float = 4.5, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    add_inline_formatted_runs(p, text, base_size=size)


def add_bullet(doc, text: str, symbol: str = "▪ ", size: float = 9.3) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.10
    rs = p.add_run(symbol)
    rs.font.name = "Calibri"
    rs.font.size = Pt(size)
    rs.font.bold = True
    rs.font.color.rgb = NAVY_RGB
    add_inline_formatted_runs(p, text, base_size=size)


def add_styled_table(doc, headers: list[str], rows: list[list[str]], col_widths: list[float] | None = None,
                     highlight_rows: set[int] | None = None, font_size: float = 8.2, footnote: str | None = None) -> None:
    highlight_rows = highlight_rows or set()
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header
    hdr_row = tbl.rows[0]
    repeat_header_row(hdr_row)
    prevent_row_split(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=45, bottom=45, left=55, right=55)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = WHITE_RGB

    for i, rdata in enumerate(rows):
        row = tbl.rows[i + 1]
        prevent_row_split(row)
        is_hi = i in highlight_rows
        bg = TOTAL_HEX if is_hi else (GRAY_HEX if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=32, bottom=32, left=55, right=55)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            clean_v = str(val).replace("**", "").replace("*", "").replace("`", "")
            r = p.add_run(clean_v)
            r.font.name = "Calibri"
            r.font.size = Pt(font_size)
            r.font.bold = is_hi or (j == 0 and str(val).startswith("**"))
            r.font.color.rgb = NAVY_RGB if is_hi else DARK_RGB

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
        rf.font.size = Pt(7.5)
        rf.font.italic = True
        rf.font.color.rgb = MUTED_RGB


def add_chart(doc, filename: str, caption: str, width_in: float = 5.85) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(5)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    run.add_picture(str(CHARTS_DIR / filename), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    rc = p_cap.add_run(caption)
    rc.font.name = "Calibri"
    rc.font.size = Pt(8.2)
    rc.font.italic = True
    rc.font.color.rgb = MUTED_RGB


def parse_md_sections(md_path: Path) -> dict[str, list[str]]:
    """Split a markdown document by top-level `# N. TITLE` sections."""
    lines = md_path.read_text().splitlines()
    sections: dict[str, list[str]] = {}
    cur = "HEADER"
    sections[cur] = []
    for ln in lines:
        if re.match(r"^#\s+\d+\.", ln):
            cur = ln.lstrip("#").strip()
            sections[cur] = []
        else:
            sections[cur].append(ln)
    return sections


def render_md_lines(doc, lines: list[str]) -> None:
    """Render markdown prose, ### subheadings, bullets, and pipe tables into clean Word elements."""
    i = 0
    n = len(lines)
    while i < n:
        ln = lines[i].strip()
        if not ln or ln == "---":
            i += 1
            continue
        # Pipe table
        if ln.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            hdr = [c.strip().replace("**", "").replace("`", "") for c in ln.strip("|").split("|")]
            i += 2
            rows = []
            hi = set()
            while i < n and lines[i].strip().startswith("|"):
                rcells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if any("Total" in c or "AbbVie" in c or "Median" in c or "Blended" in c for c in rcells[:1]):
                    hi.add(len(rows))
                rows.append(rcells)
                i += 1
            add_styled_table(doc, hdr, rows, highlight_rows=hi, font_size=7.9)
            continue
        if ln.startswith("### "):
            add_sub_heading(doc, ln[4:].strip())
        elif ln.startswith("## "):
            add_sub_heading(doc, ln[3:].strip())
        elif ln.startswith("- ") or re.match(r"^\d+\.\s+", ln):
            txt = re.sub(r"^(-\s+|\d+\.\s+)", "", ln)
            add_bullet(doc, txt)
        elif ln.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.2)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(4)
            add_inline_formatted_runs(p, ln[2:].strip(), base_size=8.8, base_color=NAVY_RGB, base_italic=True)
        elif ln.startswith("*") and ln.endswith("*") and not ln.startswith("**"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(4)
            add_inline_formatted_runs(p, ln.strip("*"), base_size=7.8, base_color=MUTED_RGB, base_italic=True)
        else:
            add_body_para(doc, ln)
        i += 1


def build_docx() -> None:
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_val = wb["Valuation Summary"]
    ws_wacc = wb["WACC"]
    ws_cmp = wb["Comparable Companies"]

    meta = SNAP["meta"]
    doc = docx.Document()

    # Page Setup: 0.65" margins for dense institutional layout
    for sec in doc.sections:
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)
        sec.left_margin = Inches(0.65)
        sec.right_margin = Inches(0.65)
        sec.different_first_page_header_footer = True
        # Running header on pages 2+
        hdr = sec.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("AbbVie Inc. (NYSE: ABBV) — Initiating Coverage | HOLD | Target Price: $291.00 | DRAFT — INTERNAL REVIEW ONLY")
        hr.font.name = "Calibri"
        hr.font.size = Pt(7.5)
        hr.font.color.rgb = MUTED_RGB
        # Running footer on pages 2+
        ftr = sec.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fr = fp.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: November 30, 2026 | [ANALYST NAME — REVIEW REQUIRED]")
        fr.font.name = "Calibri"
        fr.font.size = Pt(7.5)
        fr.font.color.rgb = MUTED_RGB

    # =========================================================================
    # PAGE 1: INSTITUTIONAL TEAR SHEET (Fits strictly on Page 1!)
    # =========================================================================
    # Top Draft Compliance Banner
    t_ban = doc.add_table(rows=1, cols=1)
    t_ban.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_ban = t_ban.rows[0].cells[0]
    set_cell_shading(c_ban, WARN_HEX)
    set_cell_margins(c_ban, top=30, bottom=30, left=80, right=80)
    p_ban = c_ban.paragraphs[0]
    p_ban.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ban.paragraph_format.space_before = Pt(0)
    p_ban.paragraph_format.space_after = Pt(0)
    r_ban = p_ban.add_run("DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)  |  PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]")
    r_ban.font.name = "Calibri"
    r_ban.font.size = Pt(8.0)
    r_ban.font.bold = True
    r_ban.font.color.rgb = RED_RGB

    # Masthead Banner (2 columns: Left Title, Right Rating & Price Target)
    t_head = doc.add_table(rows=1, cols=2)
    t_head.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_l, c_r = t_head.rows[0].cells[0], t_head.rows[0].cells[1]
    c_l.width, c_r.width = Inches(4.7), Inches(2.5)
    set_cell_shading(c_l, NAVY_HEX)
    set_cell_shading(c_r, TOTAL_HEX)
    set_cell_margins(c_l, top=70, bottom=70, left=90, right=80)
    set_cell_margins(c_r, top=70, bottom=70, left=80, right=90)

    pl = c_l.paragraphs[0]
    pl.paragraph_format.space_after = Pt(2)
    rl1 = pl.add_run("INITIATING COVERAGE  |  LARGE-CAP BIOPHARMACEUTICALS\n")
    rl1.font.name = "Calibri"; rl1.font.size = Pt(8.5); rl1.font.bold = True; rl1.font.color.rgb = RGBColor(0xBD, 0xD7, 0xEE)
    rl2 = pl.add_run("AbbVie Inc. (NYSE: ABBV)\n")
    rl2.font.name = "Calibri"; rl2.font.size = Pt(17); rl2.font.bold = True; rl2.font.color.rgb = WHITE_RGB
    rl3 = pl.add_run("Report Date: November 30, 2026  |  Market Close: November 27, 2026  |  SEC CIK: 0001551152")
    rl3.font.name = "Calibri"; rl3.font.size = Pt(7.8); rl3.font.color.rgb = RGBColor(0xD9, 0xE1, 0xF2)

    pr = c_r.paragraphs[0]
    pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr.paragraph_format.space_after = Pt(0)
    rr1 = pr.add_run(f"RATING: {meta['rating']}\n")
    rr1.font.name = "Calibri"; rr1.font.size = Pt(13); rr1.font.bold = True; rr1.font.color.rgb = NAVY_RGB
    rr2 = pr.add_run(f"12M Target Price: ${meta['target_rounded']:.2f}\n")
    rr2.font.name = "Calibri"; rr2.font.size = Pt(11); rr2.font.bold = True; rr2.font.color.rgb = DARK_RGB
    rr3 = pr.add_run(f"Current Price: ${meta['current_price']:.2f} ({meta['implied_return']*100:+.1f}%)\nTotal Return (incl. 2.5% Div): {meta['total_return']*100:+.1f}%")
    rr3.font.name = "Calibri"; rr3.font.size = Pt(8.2); rr3.font.color.rgb = DARK_RGB

    # Compact Market Data Strip
    t_strip = doc.add_table(rows=2, cols=6)
    t_strip.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_strip)
    strip_hdrs = ["Market Cap", "Standard EV", "Gross / Net Debt", "Skyrizi CC (FV)", "52-Week Range", "Fwd Div / Yield"]
    strip_vals = [
        f"${meta['market_cap']/1000:.1f}B",
        f"${meta['current_ev']/1000:.1f}B",
        f"${meta['gross_debt']/1000:.1f}B / ${(meta['gross_debt']-meta['cash'])/1000:.1f}B",
        f"${meta['contingent_consideration']/1000:.1f}B",
        "$190.75 – $302.98",
        "$7.28 / 2.49%",
    ]
    for j in range(6):
        c0 = t_strip.rows[0].cells[j]; set_cell_shading(c0, SUB_HEX); set_cell_margins(c0, 22, 22, 35, 35)
        p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(strip_hdrs[j]); r0.font.name = "Calibri"; r0.font.size = Pt(7.5); r0.font.bold = True; r0.font.color.rgb = NAVY_RGB
        c1 = t_strip.rows[1].cells[j]; set_cell_margins(c1, 25, 25, 35, 35)
        p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(strip_vals[j]); r1.font.name = "Calibri"; r1.font.size = Pt(8.2); r1.font.bold = True; r1.font.color.rgb = DARK_RGB

    # Headline Callout & 4 Quantified Tear-Sheet Bullets
    p_hook = doc.add_paragraph()
    p_hook.paragraph_format.space_before = Pt(6)
    p_hook.paragraph_format.space_after = Pt(3)
    rh = p_hook.add_run("Triumphant Post-Humira Reinvention Already Priced In — Initiate at HOLD ($291 Target)")
    rh.font.name = "Calibri"; rh.font.size = Pt(11.0); rh.font.bold = True; rh.font.color.rgb = NAVY_RGB

    tear_bullets = [
        "**Immunology Powerhouse & April 2037 Rinvoq Runway:** Skyrizi ($15.76B 9M26, +25.6%) and Rinvoq ($7.35B 9M26, +23.9%) reached a $31B+ annualized run-rate, eclipsing Humira's peak while Humira faded to 4.3% of sales. Rinvoq's Sept 2025 settlement extends U.S. exclusivity to April 2037, and the $10.6B Apogee Therapeutics deal (closed Sept 3, 2026) adds long-acting IL-13/TSLP biologics.",
        "**Neuroscience Inflection Offsets Oncology IRA Pressure:** Neuroscience surged +20.8% YoY in 9M26 ($9.49B) led by Vraylar, Botox Therapeutic, Ubrelvy, Qulipta, and Vyalev (+148%), reinforced by Q3 2026 FDA approval of Juvmo (tavapadon) in Parkinson's — cushioning Imbruvica's -36.1% U.S. decline under Jan 2026 IRA Medicare MFP cuts.",
        "**Disciplined Accounting for $27.3B Skyrizi Contingent Consideration & $80.9B Gross Debt:** Funding Apogee lifted gross debt to $80.9B ($70.1B net debt), while AbbVie's $27.3B Skyrizi royalty liability drives $3.5B–$5.5B/yr in operating cash outflows. Deducting $27.3B explicitly in our DCF bridge avoids perpetuity distortion and double-counting.",
        "**Balanced Risk/Reward After +53% Rally Off 52W Low:** At $291.88 (18.0x Street FY27E P/E; 18.4x YF LTM EV/EBITDA vs. 16.0x / 15.4x peer medians), ABBV trades squarely at our $291.00 target (50% DCF $298.80 / 25% EV/EBITDA $295.02 / 25% Adj. P/E $270.27; Bear $212 / Bull $370). Pullbacks below $253 offer compelling entry.",
    ]
    for tb in tear_bullets:
        add_bullet(doc, tb, symbol="■ ", size=8.4)

    # Page 1 Figure 1 Stock Chart (compact so Table fits cleanly on Page 1!)
    p_fig1 = doc.add_paragraph()
    p_fig1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig1.paragraph_format.space_before = Pt(2)
    p_fig1.paragraph_format.space_after = Pt(1)
    p_fig1.add_run().add_picture(str(CHARTS_DIR / "chart_01_stock_price_performance.png"), width=Inches(4.25))
    p_f1c = doc.add_paragraph()
    p_f1c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_f1c.paragraph_format.space_after = Pt(2)
    rf1 = p_f1c.add_run("Figure 1: AbbVie Inc. (ABBV) 3-Year Share Price & Relative Performance vs. S&P 500 & XLV (through Nov 27, 2026)")
    rf1.font.name = "Calibri"; rf1.font.size = Pt(7.3); rf1.font.italic = True; rf1.font.color.rgb = MUTED_RGB

    # Page 1 Compact Financial Summary Table (Live from Excel!)
    cols_p1 = [6, 7, 9, 10, 11, 12, 13]  # FY24A, FY25A, FY26E..FY30E
    hdr_p1 = ["Financial Summary ($M, ex EPS)", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    def fmt_row(ws, row_i, mode="curr"):
        vals = []
        for c in cols_p1:
            v = ws.cell(row_i, c).value
            if mode == "curr": vals.append(f"${v:,.0f}")
            elif mode == "pct": vals.append(f"{v*100:.1f}%")
            elif mode == "eps": vals.append(f"${v:.2f}")
            elif mode == "mult": vals.append(f"{v:.1f}x")
        return vals

    rows_p1 = [
        ["Net Revenues ($M)"] + fmt_row(ws_is, 6, "curr"),
        ["  YoY Growth %"] + fmt_row(ws_is, 7, "pct"),
        ["GAAP Operating Earnings (EBIT)"] + fmt_row(ws_is, 16, "curr"),
        ["GAAP EBITDA (SBC Expensed)"] + fmt_row(ws_is, 37, "curr"),
        ["GAAP Diluted EPS ($)"] + fmt_row(ws_is, 31, "eps"),
        ["Non-GAAP Adj. Diluted EPS ($)*"] + fmt_row(ws_is, 48, "eps"),
        ["Levered Free Cash Flow ($M)"] + fmt_row(ws_cf, 37, "curr"),
        ["Annual Dividend / Share ($)"] + fmt_row(ws_is, 49, "eps"),
    ]
    add_styled_table(
        doc, hdr_p1, rows_p1,
        col_widths=[2.25, 0.68, 0.68, 0.68, 0.68, 0.68, 0.68, 0.68],
        highlight_rows={0, 5}, font_size=7.3,
        footnote="Source: AbbVie Form 10-K/10-Q; FY26E–FY30E Analyst Model [ASSUMPTION]. *FY27E–FY30E Adj. EPS includes $1,500M/yr recurring Acquired IPR&D."
    )

    doc.add_page_break()

    # =========================================================================
    # SECTION 1: EXECUTIVE INVESTMENT THESIS & KEY DEBATE POINTS
    # =========================================================================
    add_section_heading(doc, "1. Executive Investment Thesis & Key Debate Points")
    add_body_para(
        doc,
        "We initiate coverage of **AbbVie Inc. (NYSE: ABBV)** with a **HOLD** rating and a **12-Month Target Price of $291.00** "
        "(derived from a 50% Perpetuity DCF / 25% FY27E EV/EBITDA / 25% FY27E Adjusted P/E blend), representing **-0.3% price return** "
        "and **+2.2% total return** including AbbVie's newly increased **$7.28 annualized dividend** (2.49% forward yield) from the "
        "November 27, 2026 closing price of **$291.88**."
    )
    add_body_para(
        doc,
        "AbbVie stands as the benchmark case study in large-cap pharmaceutical lifecycle renewal. Just three years after U.S. biosimilars "
        "dismantled Humira's $21.2 billion peak franchise, AbbVie has delivered record net revenues ($61.16 billion in FY2025; $66.01 billion "
        "LTM Q3 2026) and returned to double-digit top-line growth (+10.9% YoY in 9M 2026). Yet equity investing is fundamentally an exercise "
        "in expectations versus price. Having rallied **+53.0%** off its 52-week low of $190.75 to $291.88, AbbVie now commands an **18.0x Street "
        "FY27E P/E** and **18.4x Yahoo Finance LTM EV/EBITDA** — well above large-cap biopharma peer medians (16.0x and 15.4x). Our institutional "
        "valuation framework balances AbbVie's elite immunology and neuroscience execution against three structural realities: (1) **$80.9 billion** "
        "in post-Apogee gross financial debt, (2) a **$27.3 billion** Skyrizi contingent consideration royalty obligation (~$15.35/share equity drag), "
        "and (3) the looming 2033 Skyrizi composition-of-matter LOE and expanding IRA Medicare price-negotiation footprint."
    )

    # Bull vs. Bear Debate Table
    add_styled_table(
        doc,
        ["Key Investment Debate", "Bull Case Perspective (Target: $370 / +26.8%)", "Bear Case Perspective (Target: $212 / -27.4%)"],
        [
            ["Skyrizi & Rinvoq Peak Potential", "Combined franchise surges past $48B+ by FY30E on SC Crohn's induction, vitiligo, and April 2037 Rinvoq LOE.", "Oral IL-23 (JNJ icotrokinra), Tremfya IBD, and PBM rebating slow growth below 10% by FY28E ahead of 2033 Skyrizi LOE."],
            ["Apogee & BD Pipeline ROI", "Zumilokibart (Q3M/Q6M IL-13) captures $4B+ AD/asthma share; Juvmo, etentamig, lutikizumab & ABBV-295 drive 2030s wave.", "Clinical attrition echoes $4.5B emraclidine write-down; $10.6B Apogee price dilutes near-term ROIC and adds leverage."],
            ["IRA & Pricing Exposure", "Biologic-heavy mix (13-year IRA shield for Skyrizi/zumilokibart/Botox) insulates >70% of operating profit.", "Imbruvica (-36% U.S. 9M26) previews painful 2028–2031 MFP cuts across Venclexta, Vraylar, Linzess, and Rinvoq."],
            ["Balance Sheet & Cash Returns", "$25B–$31B/yr Levered FCF funds 5%+ Dividend King raises while cutting Net Debt from $70B to $25B by FY30E.", "$80.9B gross debt + $27.3B Skyrizi CC + 5.3% refinancing coupons constrain buybacks and cap multiple expansion."],
        ],
        col_widths=[1.6, 2.8, 2.8], font_size=8.0
    )

    # =========================================================================
    # SECTIONS 2–9: COMPANY 101 RESEARCH (Verbatim Prose from Task 1 + Charts)
    # =========================================================================
    res_secs = parse_md_sections(RES_MD)

    sec_chart_map = {
        "1. COMPANY OVERVIEW": [
            ("chart_02_total_revenue_trajectory.png", "Figure 2: Consolidated Net Revenues ($B) & YoY Growth Trajectory (FY21A–FY30E)"),
            ("chart_03_revenue_by_product_stacked_area.png", "Figure 3: Revenue by Therapeutic Franchise — Stacked Area (FY21A–FY30E)"),
        ],
        "4. PRODUCTS & SERVICES": [
            ("chart_05_immunology_transition.png", "Figure 4: Immunology Reinvention — Skyrizi + Rinvoq vs. Humira Biosimilar Tail (FY21A–FY30E)"),
            ("chart_06_neuroscience_growth_engine.png", "Figure 5: Neuroscience Franchise Ramp — Vraylar, Botox Therapeutic, CGRPs & Parkinson's"),
            ("chart_07_oncology_transformation.png", "Figure 6: Oncology Portfolio Pivot — Imbruvica IRA Impact vs. Venclexta, Elahere, Epkinly & Etentamig"),
            ("chart_08_aesthetics_portfolio.png", "Figure 7: Aesthetics Portfolio — Botox Cosmetic Recovery & Juvederm Stabilization (FY21A–FY30E)"),
        ],
        "5. CUSTOMERS & GO-TO-MARKET": [
            ("chart_04_revenue_by_geography_stacked_bar.png", "Figure 8: Geographic Revenue Disaggregation — U.S. vs. International & U.S. Mix % (FY21A–FY30E)"),
            ("chart_09_international_country_mix.png", "Figure 9: Top 10 International Country Markets — FY2025A Net Revenues ($14.56B Total Intl.)"),
        ],
        "7. COMPETITIVE LANDSCAPE": [
            ("chart_17_peer_growth_vs_margin.png", "Figure 10: Large-Cap Biopharma Competitive Positioning — Revenue Growth vs. EBITDA Margin"),
        ],
    }

    sec_num = 2
    for key, lines in res_secs.items():
        if key in ("HEADER", "10. DATA SOURCES & PRIMARY FILINGS"):
            continue
        clean_title = re.sub(r"^\d+\.\s*", "", key).title()
        add_section_heading(doc, f"{sec_num}. {clean_title}")
        render_md_lines(doc, lines)
        if key in sec_chart_map:
            for cfile, ccap in sec_chart_map[key]:
                add_chart(doc, cfile, ccap)
        sec_num += 1

    # =========================================================================
    # SECTION 11: INTEGRATED FINANCIAL MODEL & PROJECTION ASSUMPTIONS
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, f"{sec_num}. Integrated Financial Model & Projection Assumptions (FY2021A–FY2030E)")
    add_body_para(
        doc,
        "Our integrated 9-tab financial model (`ABBV_Financial_Model_2026-11-30.xlsx`) disaggregates AbbVie's top line across **22 individual product lines** "
        "spanning all five therapeutic franchises, reconciles U.S. vs. International geographic mix to $0.00 variance, and integrates full GAAP Income Statement, "
        "Cash Flow Statement, and Balance Sheet roll-forwards (Balance Sheet Check = $0.00 across all 11 periods and all three scenarios). Below we present "
        "our core historical and Base Case projected financial statements extracted directly from the LibreOffice-recalculated workbook."
    )

    # Table: Disaggregated Franchise & Key Product Revenue Build (FY23A-FY30E)
    add_sub_heading(doc, "A. Disaggregated Revenue Forecast by Franchise & Key Blockbusters ($M)")
    ws_rev = wb["Revenue Model"]
    rev_rows_idx = []
    target_rev_lbls = [
        "Skyrizi", "Rinvoq", "Humira", "Total Immunology",
        "Vraylar", "Botox Therapeutic", "Ubrelvy", "Qulipta", "Vyalev", "Total Neuroscience",
        "Imbruvica", "Venclexta", "Elahere", "Total Oncology",
        "Botox Cosmetic", "Total Aesthetics", "Total Eye Care & Other Key Products",
        "TOTAL NET REVENUES (BY FRANCHISE)"
    ]
    rev_lbl_to_r = {}
    for rr in range(6, 55):
        v = ws_rev.cell(rr, 2).value
        if v:
            rev_lbl_to_r[v.strip()] = rr
    cols_m = [5, 6, 7, 8, 9, 10, 11, 12, 13]  # FY23A..FY25A, LTM Q3 26A, FY26E..FY30E
    hdr_m = ["Product / Franchise ($M)", "FY23A", "FY24A", "FY25A", "LTM 3Q26", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rev_tbl_rows = []
    rev_hi = set()
    for lbl in target_rev_lbls:
        rr = rev_lbl_to_r[lbl]
        is_tot = lbl.startswith("Total") or lbl.startswith("TOTAL")
        if is_tot:
            rev_hi.add(len(rev_tbl_rows))
        disp = lbl.replace("TOTAL NET REVENUES (BY FRANCHISE)", "Total Net Revenues") if is_tot else f"  {lbl}"
        rev_tbl_rows.append([disp] + [f"{ws_rev.cell(rr, c).value:,.0f}" for c in cols_m])
    add_styled_table(
        doc, hdr_m, rev_tbl_rows, highlight_rows=rev_hi, font_size=7.4,
        footnote="Source: AbbVie FY2025 Form 10-K Note 16, Q3 2026 Form 10-Q; FY26E–FY30E Base Case [ASSUMPTION]."
    )

    # Table: Consolidated GAAP Income Statement + Non-GAAP Memo
    add_sub_heading(doc, "B. Consolidated Statement of Earnings (US GAAP Primary + Non-GAAP Memo, $M)")
    is_pick = [
        (6, "Net Revenues", "curr", True),
        (8, "Cost of Products Sold (GAAP)", "curr", False),
        (9, "Gross Profit (GAAP)", "curr", True),
        (10, "  GAAP Gross Margin %", "pct", False),
        (42, "  Adjusted Gross Margin % (ex-Amort.)", "pct", False),
        (11, "Selling, General & Administrative", "curr", False),
        (12, "Research & Development", "curr", False),
        (13, "Acquired IPR&D & Milestones", "curr", False),
        (16, "Operating Earnings (GAAP EBIT)", "curr", True),
        (17, "  GAAP Operating Margin %", "pct", False),
        (37, "Memo: GAAP EBITDA (SBC Expensed)", "curr", True),
        (38, "  GAAP EBITDA Margin %", "pct", False),
        (18, "Interest Expense, net", "curr", False),
        (20, "Other Expense, net (incl. CC FV)", "curr", False),
        (22, "Income Tax Expense / (Benefit)", "curr", False),
        (26, "GAAP Net Earnings (AbbVie Inc.)", "curr", True),
        (31, "GAAP Diluted EPS ($)", "eps", True),
        (48, "Non-GAAP Adjusted Diluted EPS ($)", "eps", True),
    ]
    is_tbl_rows, is_hi = [], set()
    for rr, lbl, mode, hi in is_pick:
        if hi: is_hi.add(len(is_tbl_rows))
        vals = []
        for c in cols_m:
            v = ws_is.cell(rr, c).value
            if mode == "curr": vals.append(f"{v:,.0f}")
            elif mode == "pct": vals.append(f"{v*100:.1f}%")
            elif mode == "eps": vals.append(f"${v:.2f}")
        is_tbl_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Income Statement ($M, ex EPS)"] + hdr_m[1:], is_tbl_rows, highlight_rows=is_hi, font_size=7.4,
        footnote="Source: ABBV_Financial_Model_2026-11-30.xlsx (Income Statement tab). SBC strictly expensed in GAAP EBIT/EBITDA."
    )

    add_chart(doc, "chart_10_gross_and_operating_margins.png", "Figure 11: GAAP vs. Adjusted Gross & Operating Margin Expansion (FY21A–FY30E)")
    add_chart(doc, "chart_11_ebitda_and_margin_trajectory.png", "Figure 12: GAAP EBITDA ($B) & Margin Profile (SBC Strictly Expensed, FY21A–FY30E)")
    add_chart(doc, "chart_12_gaap_vs_adjusted_eps.png", "Figure 13: Earnings Quality — GAAP vs. Non-GAAP Adjusted Diluted EPS Bridge (FY21A–FY30E)")

    # Table: Cash Flow & Balance Sheet Summary
    add_sub_heading(doc, "C. Cash Flow, Balance Sheet Deleveraging & Skyrizi Contingent Consideration Summary ($M)")
    cf_bs_pick = [
        (ws_cf, 16, "Cash Flow from Operations (CFO)", "curr", True),
        (ws_cf, 11, "  of which: Skyrizi CC Cash Outflows", "curr", False),
        (ws_cf, 19, "Capital Expenditures", "curr", False),
        (ws_cf, 37, "Levered Free Cash Flow (= CFO - CapEx)", "curr", True),
        (ws_cf, 20, "Acquisitions of Businesses (FY26E: Apogee)", "curr", False),
        (ws_cf, 26, "Cash Dividends Paid", "curr", False),
        (ws_cf, 27, "Share Repurchases (Treasury Stock)", "curr", False),
        (ws_bs, 6,  "Ending Cash & Equivalents (BS)", "curr", False),
        (ws_bs, 41, "Total Gross Financial Debt", "curr", True),
        (ws_bs, 42, "Net Financial Debt", "curr", False),
        (ws_bs, 48, "Skyrizi Contingent Consideration (FV)", "curr", True),
        (ws_bs, 36, "Total Stockholders' Equity / (Deficit)", "curr", False),
        (ws_bs, 55, "Net Financial Debt / GAAP EBITDA (x)", "mult", False),
        (ws_bs, 38, "Balance Sheet Check (= 0.00)", "dec2", True),
    ]
    cb_rows, cb_hi = [], set()
    for ws_t, rr, lbl, mode, hi in cf_bs_pick:
        if hi: cb_hi.add(len(cb_rows))
        vals = []
        for c in cols_m:
            v = ws_t.cell(rr, c).value
            if mode == "curr": vals.append(f"{v:,.0f}")
            elif mode == "mult": vals.append(f"{v:.1f}x")
            elif mode == "dec2": vals.append(f"{v:.2f}")
        cb_rows.append([lbl] + vals)
    add_styled_table(
        doc, ["Cash Flow & Balance Sheet ($M)"] + hdr_m[1:], cb_rows, highlight_rows=cb_hi, font_size=7.4,
        footnote="Source: ABBV_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & Balance Sheet tabs). Balance Sheet balances to $0.00 every period."
    )

    add_chart(doc, "chart_13_free_cash_flow_and_conversion.png", "Figure 14: Operating Cash Flow, Levered FCF & Skyrizi Royalty Cash Outflows (FY21A–FY30E)")
    add_chart(doc, "chart_14_capital_allocation_waterfall.png", "Figure 15: Cumulative 5-Year Capital Allocation Priorities (FY26E–FY30E)")
    add_chart(doc, "chart_15_debt_deleveraging_and_cc.png", "Figure 16: Post-Apogee Debt Deleveraging & Skyrizi Contingent Consideration Trajectory")
    add_chart(doc, "chart_16_dividend_king_growth.png", "Figure 17: Dividend King Track Record — Annual Dividend Per Share Growth (FY21A–FY30E)")

    # =========================================================================
    # SECTION 12: COMPREHENSIVE VALUATION ANALYSIS (Task 3 + Charts 18, 28, 32)
    # =========================================================================
    doc.add_page_break()
    sec_num += 1
    add_section_heading(doc, f"{sec_num}. Valuation Analysis, Sensitivities & Price Target Derivation")

    val_secs = parse_md_sections(VAL_MD)
    val_chart_map = {
        "4. DISCOUNTED CASH FLOW (DCF) ANALYSIS & SENSITIVITIES": [
            ("chart_28_dcf_sensitivity_heatmap.png", "Figure 18: DCF 5×5 Live-Formula Sensitivity Heatmap (WACC × Terminal Growth g)"),
        ],
        "5. COMPARABLE COMPANY ANALYSIS & PRECEDENT M&A CROSS-CHECK": [
            ("chart_18_peer_valuation_multiples.png", "Figure 19: Large-Cap Biopharma Trading Multiples — LTM EV/EBITDA & NTM P/E"),
        ],
        "6. BLENDED 12-MONTH PRICE TARGET & SCENARIO ANALYSIS": [
            ("chart_32_valuation_football_field.png", "Figure 20: Multi-Methodology Valuation Football Field ($291.00 Target vs. $291.88 Current)"),
        ],
    }
    for key, lines in val_secs.items():
        if key == "HEADER":
            continue
        add_sub_heading(doc, key)
        render_md_lines(doc, lines)
        if key in val_chart_map:
            for cfile, ccap in val_chart_map[key]:
                add_chart(doc, cfile, ccap)

    # =========================================================================
    # APPENDIX A: DATA SOURCES & REFERENCES
    # =========================================================================
    doc.add_page_break()
    add_section_heading(doc, "Appendix A: Data Sources & Primary Filings")
    if "10. DATA SOURCES & PRIMARY FILINGS" in res_secs:
        render_md_lines(doc, res_secs["10. DATA SOURCES & PRIMARY FILINGS"])
    add_body_para(
        doc,
        "SEC EDGAR Archive Index for AbbVie Inc. (CIK 0001551152): https://www.sec.gov/edgar/browse/?CIK=0001551152. "
        "All historical financial statements, product/geographic revenue tables, debt maturities, contingent consideration fair values, "
        "equity award counts, and executive disclosures were extracted directly from primary SEC EDGAR filings and verified deterministically "
        "against live SEC XBRL companyfacts and Yahoo Finance market feeds as of November 27, 2026."
    )

    # =========================================================================
    # APPENDIX B: DISCLOSURES & IMPORTANT DISCLAIMERS
    # =========================================================================
    add_section_heading(doc, "Appendix B: Disclosures & Important Disclaimers")
    disclaimers = [
        "DRAFT STATUS — INTERNAL REVIEW ONLY: This document is an internal institutional equity research draft prepared solely for human analyst review and discussion. It has not been approved for external publication, client distribution, or trade execution. Analyst sign-off required: [ANALYST NAME — REVIEW REQUIRED].",
        "NOT INVESTMENT ADVICE: Nothing in this report constitutes personalized investment advice, a recommendation to buy, sell, or hold any security, or an offer or solicitation to purchase or sell any financial instrument. Investors should conduct independent due diligence and consult qualified financial, legal, and tax advisors prior to making any investment decision.",
        "RATING SYSTEM DEFINITION: Our standardized 12-month rating scale defines BUY as expected price return >= +15.0%, HOLD as expected price return between -10.0% and +15.0%, and SELL as expected price return <= -10.0%, measured relative to the current share price as of the report's market close date (November 27, 2026).",
        "GAAP VS. NON-GAAP DISCLOSURE: Statutory US GAAP financial metrics and Non-GAAP Adjusted metrics are strictly separated and reconciled throughout this report and the accompanying financial model. Stock-Based Compensation is treated as a real economic expense inside GAAP EBIT, GAAP EBITDA, and DCF Unlevered Free Cash Flow.",
        "FORWARD-LOOKING ESTIMATES & ASSUMPTIONS: All forward financial projections (FY2026E–FY2030E), terminal growth rates, discount rates, and scenario probabilities represent analytical assumptions tagged [ASSUMPTION] and involve substantial clinical, regulatory, competitive, pricing (IRA), and macroeconomic uncertainty. Actual results may differ materially.",
    ]
    for d_txt in disclaimers:
        add_body_para(doc, d_txt, space_after=4.0, size=8.5)

    doc.save(OUT_DOCX)
    print(f"Saved {OUT_DOCX} ({OUT_DOCX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_docx()
